(function (global) {
  "use strict";

  const StockHub = (global.StockHub = global.StockHub || {});

  function norm(v) {
    return String(v ?? "").trim().toLowerCase().replace(/\s+/g, " ");
  }

  function num(v) {
    if (typeof v === "number") return Number.isFinite(v) ? v : 0;
    const cleaned = String(v ?? "").replace(/[£,\s]/g, "");
    const n = parseFloat(cleaned);
    return Number.isFinite(n) ? n : 0;
  }

  function parseAllowFlag(val) {
    if (val === undefined || val === null || val === "") return true;
    if (typeof val === "boolean") return val;
    if (typeof val === "number") return val !== 0;
    const s = String(val).trim().toLowerCase();
    return !["false", "0", "no", "n", "off", "disabled"].includes(s);
  }

  function parseExcelDateISO(val) {
    if (val === undefined || val === null || val === "") return "";
    if (val instanceof Date && !isNaN(val.getTime())) {
      return val.toISOString().slice(0, 10);
    }
    if (typeof val === "number" && val > 15000 && val < 90000) {
      const d = new Date(Math.round((val - 25569) * 86400 * 1000));
      return isNaN(d.getTime()) ? "" : d.toISOString().slice(0, 10);
    }
    const s = String(val).trim();
    if (!s) return "";

    // ISO YYYY-MM-DD
    let m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
    if (m) {
      return `${m[1]}-${m[2].padStart(2, "0")}-${m[3].padStart(2, "0")}`;
    }

    // DD-Mon-YY or DD-Mon-YYYY (e.g. 12-Jan-24)
    const months = { jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6, jul: 7, aug: 8, sep: 9, oct: 10, nov: 11, dec: 12 };
    m = s.match(/^(\d{1,2})[-\s]([A-Za-z]{3})[-\s](\d{2,4})$/);
    if (m) {
      const mon = months[m[2].toLowerCase()];
      if (mon) {
        let yr = parseInt(m[3], 10);
        if (yr < 100) yr += yr >= 70 ? 1900 : 2000;
        return `${yr}-${String(mon).padStart(2, "0")}-${m[1].padStart(2, "0")}`;
      }
    }

    // UK DD/MM/YYYY or DD/MM/YY
    m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})$/);
    if (m) {
      let yr = parseInt(m[3], 10);
      if (yr < 100) yr += yr >= 70 ? 1900 : 2000;
      return `${yr}-${m[2].padStart(2, "0")}-${m[1].padStart(2, "0")}`;
    }

    const parsed = new Date(s);
    return !isNaN(parsed.getTime()) ? parsed.toISOString().slice(0, 10) : "";
  }

  function extractStockLengthM(desc) {
    const m = String(desc || "").match(/(\d+(?:\.\d+)?)\s*m\b(?!m)/i);
    if (m) {
      const v = parseFloat(m[1]);
      if (v > 0 && v <= 30) return v;
    }
    return 0;
  }

  function extractPackCount(text) {
    const s = String(text || "");
    let m = s.match(/(\d[\d,]*)\s*(?:per\s*(?:pack|box)|pack|box|pk)\b/i);
    if (m) {
      const v = parseFloat(m[1].replace(/,/g, ""));
      if (v > 1) return v;
    }
    m = s.match(/\b(?:pack|box)\s*(?:of\s*)?(\d[\d,]*)/i);
    if (m) {
      const v = parseFloat(m[1].replace(/,/g, ""));
      if (v > 1) return v;
    }
    return 0;
  }

  function isPerMetreText(text) {
    const s = String(text || "").trim();
    if (!s) return false;
    return /met(?:re|er)s?|\bmtr\b|^m$/i.test(s);
  }

  function findStockSheetInfo(wb) {
    const names = wb.SheetNames || [];
    const checkSheet = (ws) => {
      const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "" });
      const scanLimit = Math.min(5, rows.length);
      for (let r = 0; r < scanLimit; r++) {
        const hdr = (rows[r] || []).map(c => norm(c));
        if (hdr.some(c => c === "cn_ref" || c.includes("cn_ref"))) {
          return { rows, headerRowIdx: r, format: "components" };
        }
        if (hdr.some(c => c.includes("stock reference"))) {
          return { rows, headerRowIdx: r, format: "legacy" };
        }
      }
      return null;
    };

    const preferred = names.find(n => {
      const nl = norm(n);
      return nl === "warehouse_stock" || nl === "warehouse stock" || nl.includes("component");
    });
    if (preferred) {
      const hit = checkSheet(wb.Sheets[preferred]);
      if (hit) return hit;
    }

    for (const n of names) {
      const hit = checkSheet(wb.Sheets[n]);
      if (hit) return hit;
    }
    return null;
  }

  function parseWorkbook(wb, sourceFile) {
    const info = findStockSheetInfo(wb);
    if (!info) {
      throw new Error("Could not find a valid Components (cn_ref) or Warehouse_Stock worksheet.");
    }

    const rawRows = info.rows;
    const headerRowIdx = info.headerRowIdx;
    const hdr = rawRows[headerRowIdx].map(h => norm(h));

    const findCol = (needles, fallbackIdx) => {
      const list = Array.isArray(needles) ? needles : [needles];
      for (const n of list) {
        const idx = hdr.findIndex(h => h === n || h.includes(n));
        if (idx >= 0) return idx;
      }
      return fallbackIdx;
    };

    const colLastIssued = findCol(["last issued", "last_issued", "last updated", "cn_lastiss"], -1);
    const items = [];
    const seen = new Set();

    if (info.format === "components") {
      const colRef = findCol("cn_ref", 0);
      const colDesc = findCol("cn_desc", 1);
      const colFact = findCol("cn_fact", 2);
      const colLength = findCol("length", 3);
      const colCfName = findCol("cf_name", 4);
      const colCfDesc = findCol("cf_desc", 5);
      const colCost = findCol("cn_cost", 6);
      const colUnitW = findCol(["cn_unitw", "cn_unit_w"], 7);
      const colAllowPo = findCol("cn_allowpo", 8);

      for (let r = headerRowIdx + 1; r < rawRows.length; r++) {
        const row = rawRows[r];
        const code = String(row[colRef] ?? "").trim().toUpperCase();
        const desc = String(row[colDesc] ?? "").trim();
        if (!code || seen.has(code)) continue;
        seen.add(code);

        const lengthM = num(row[colLength]);
        const cfName = String(row[colCfName] ?? "").trim();
        const cfDesc = String(row[colCfDesc] ?? "").trim();
        const rawCostPence = num(row[colCost]);
        const costGBP = Math.round((rawCostPence / 100) * 10000) / 10000;
        const excelPackQty = extractPackCount(cfName) || extractPackCount(cfDesc) || extractPackCount(desc);

        const rawUnitW = Math.max(0, num(row[colUnitW]));
        const isPerMetre = isPerMetreText(cfDesc);
        const isLengthType = /\blength\b/i.test(cfDesc);
        const weightPerMetre = isPerMetre || (isLengthType && lengthM >= 1) || lengthM > 1;
        const unitWeightKg = (weightPerMetre && !isPerMetre && lengthM > 0)
          ? Math.round((rawUnitW / lengthM) * 10000) / 10000
          : rawUnitW;

        items.push({
          code,
          desc,
          extendedDesc: "",
          supplier: String(row[colFact] ?? "").trim(),
          lengthM,
          cfName,
          cfDesc,
          rawCostPence,
          costGBP,
          excelPackQty,
          packQty: excelPackQty,
          packOverridden: false,
          rawUnitWeight: rawUnitW,
          unitWeightKg,
          weightPerMetre,
          allowPo: parseAllowFlag(row[colAllowPo]),
          lastIssued: colLastIssued >= 0 ? parseExcelDateISO(row[colLastIssued]) : ""
        });
      }
    } else {
      const colRef = findCol("stock reference", 0);
      const colDesc = findCol("description", 1);
      const colType = findCol("stock type", 3);
      const colCost = findCol("cost each", 4);
      const colAllowSales = findCol("allow sales", 7);

      for (let r = headerRowIdx + 1; r < rawRows.length; r++) {
        const row = rawRows[r];
        const code = String(row[colRef] ?? "").trim().toUpperCase();
        const desc = String(row[colDesc] ?? "").trim();
        if (!code || seen.has(code)) continue;
        seen.add(code);

        const stockType = String(row[colType] ?? "").trim();
        const costGBP = Math.round(num(row[colCost]) * 10000) / 10000;
        const excelPackQty = extractPackCount(stockType) || extractPackCount(desc);

        items.push({
          code,
          desc,
          extendedDesc: "",
          supplier: "",
          lengthM: extractStockLengthM(desc),
          cfName: stockType,
          cfDesc: stockType,
          rawCostPence: Math.round(costGBP * 100),
          costGBP,
          excelPackQty,
          packQty: excelPackQty,
          packOverridden: false,
          rawUnitWeight: 0,
          unitWeightKg: 0,
          weightPerMetre: isPerMetreText(stockType),
          allowPo: parseAllowFlag(row[colAllowSales]),
          lastIssued: colLastIssued >= 0 ? parseExcelDateISO(row[colLastIssued]) : ""
        });
      }
    }

    return {
      schemaVersion: 1,
      generatedAt: new Date().toISOString(),
      sourceFile: sourceFile || "Excel Import",
      format: info.format,
      count: items.length,
      items
    };
  }

  function parseLastIssuedMap(wb) {
    const info = findStockSheetInfo(wb);
    if (!info) {
      throw new Error("Could not find 'Stock Reference' or 'cn_ref' column in workbook.");
    }
    const rawRows = info.rows;
    const hdr = rawRows[info.headerRowIdx].map(h => norm(h));
    const findCol = (needles, fallbackIdx) => {
      const list = Array.isArray(needles) ? needles : [needles];
      for (const n of list) {
        const idx = hdr.findIndex(h => h === n || h.includes(n));
        if (idx >= 0) return idx;
      }
      return fallbackIdx;
    };

    const colRef = findCol(["stock reference", "cn_ref", "code"], 0);
    const colLast = findCol(["last issued", "last_issued", "last updated", "last_updated", "cn_lastiss"], -1);
    if (colLast < 0) {
      throw new Error("Could not find a 'Last Issued' or 'Last Updated' column in this file.");
    }

    const map = {};
    let count = 0;
    for (let r = info.headerRowIdx + 1; r < rawRows.length; r++) {
      const row = rawRows[r];
      const code = String(row[colRef] ?? "").trim().toUpperCase();
      if (!code) continue;
      const iso = parseExcelDateISO(row[colLast]);
      if (iso) {
        map[code] = iso;
        count++;
      }
    }
    return { map, count };
  }

  function diffStockItems(newItems, oldItems) {
    const oldMap = new Map((oldItems || []).map(i => [i.code, i]));
    const diffMap = new Map();
    for (const item of newItems) {
      const prev = oldMap.get(item.code);
      if (!prev) {
        diffMap.set(item.code, { status: "new", prevCost: null });
      } else {
        const delta = item.costGBP - prev.costGBP;
        if (Math.abs(delta) >= 0.005) {
          diffMap.set(item.code, {
            status: delta > 0 ? "up" : "down",
            prevCost: prev.costGBP
          });
        } else {
          diffMap.set(item.code, { status: "same", prevCost: prev.costGBP });
        }
      }
    }
    return diffMap;
  }

  StockHub.Excel = {
    parseWorkbook,
    parseLastIssuedMap,
    diffStockItems
  };
})(window);
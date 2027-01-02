// =============================================================
//  PharmaDash — Google Apps Script Backend (Code.gs)
//  Paste this entire file into your Google Apps Script editor.
//  Then Deploy > New Deployment > Web App > Anyone can access.
// =============================================================

// ---- SHEET NAMES ----
const SHEET_ITEMS    = 'Inventory Utilization Report';
const SHEET_REORDERS = 'Reorders';
const SHEET_USERS    = 'Users';
const SHEET_LOG      = 'AuditLog';

// =============================================================
//  HTTP ENTRY POINTS
// =============================================================

function doGet(e) {
  const params = e ? e.parameter : {};
  const action = params.action || '';

  // If no action parameter, serve the dashboard page (supports 'index' or 'dashboard' HTML file names)
  if (!action) {
    try {
      return HtmlService.createHtmlOutputFromFile('index')
        .setTitle('PharmaDash — Pharmacy Inventory Dashboard')
        .addMetaTag('viewport', 'width=device-width, initial-scale=1')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
    } catch (e) {
      return HtmlService.createHtmlOutputFromFile('dashboard')
        .setTitle('PharmaDash — Pharmacy Inventory Dashboard')
        .addMetaTag('viewport', 'width=device-width, initial-scale=1')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
    }
  }

  // CORS-friendly JSON response helper for API calls
  const respond = (data) =>
    ContentService
      .createTextOutput(JSON.stringify(data))
      .setMimeType(ContentService.MimeType.JSON);

  const email  = params.email  || '';
  const token  = params.token  || '';

  try {
    switch (action) {
      case 'getItems':        return respond(getItems());
      case 'getReorders':     return respond(getReorders());
      case 'getNearExpiring': return respond(getNearExpiring());
      case 'getNearExpiryNotifications': return respond(getNearExpiryNotifications());
      case 'getLocator':      return respond(getLocatorData());
      case 'getUser':      return respond(getUser(email));
      case 'getStats':     return respond(getStats());
      case 'getSheetInfo': return respond(getSheetInfo());
      case 'getMetadata':  return respond(getSheetMetadata());
      case 'checkSheetStatus': return respond(getSheetMetadata());
      case 'ping':         return respond({ status: 'ok', timestamp: new Date().toISOString() });
      default:
        return respond({ error: 'Unknown action: ' + action });
    }
  } catch (err) {
    return respond({ error: err.message, stack: err.stack });
  }
}

function doPost(e) {
  const respond = (data) =>
    ContentService
      .createTextOutput(JSON.stringify(data))
      .setMimeType(ContentService.MimeType.JSON);

  try {
    const rawContent = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const params = JSON.parse(rawContent || '{}');
    const action = params.action || '';

    switch (action) {
      case 'updateInventory': return respond(updateInventory(params));
      case 'addUser':         return respond(addUser(params));
      case 'updateUser':      return respond(updateUser(params));
      default:
        return respond({ error: 'Unknown action: ' + action });
    }
  } catch (err) {
    return respond({ error: err.message });
  }
}

// =============================================================
//  GETTERS
// =============================================================

/** Helper to parse numbers safely and handle Excel error codes. */
function safeNum(val) {
  if (val === null || val === undefined || val === '') return 0;
  if (typeof val === 'string') {
    if (val.trim().indexOf('#') === 0) return 0;
    const parsed = parseFloat(val.replace(/,/g, ''));
    return isNaN(parsed) ? 0 : parsed;
  }
  return isNaN(val) ? 0 : val;
}

/** Helper to format date cells safely. */
function formatDate(val) {
  if (val === null || val === undefined || val === '') return '';
  if (val instanceof Date) {
    return (val.getMonth() + 1) + '/' + val.getDate() + '/' + val.getFullYear();
  }
  const str = String(val).trim();
  if (str.indexOf('#') === 0) return '';
  return str;
}

/** Helper to parse a date from header cell values dynamically. */
function parseHeaderDate(val) {
  if (val === null || val === undefined || val === '') return null;
  if (val instanceof Date) return val;
  const num = Number(val);
  if (!isNaN(num) && num > 30000) {
    return new Date((num - 25569) * 86400 * 1000);
  }
  const str = String(val).trim().toLowerCase();
  if (str.indexOf('#') === 0) return null;
  
  const parts = str.split(/[- ]/);
  if (parts.length >= 2) {
    const months = {
      jan:0, feb:1, mar:2, apr:3, may:4, jun:5, jul:6, aug:7, sep:8, oct:9, nov:10, dec:11
    };
    const m = months[parts[0].substring(0,3)];
    let y = parseInt(parts[1]);
    if (m !== undefined && !isNaN(y)) {
      if (y < 100) y += 2000;
      return new Date(y, m, 1);
    }
  }
  
  const standaloneYear = parseInt(str);
  if (!isNaN(standaloneYear) && standaloneYear >= 2020 && standaloneYear <= 2030) {
    return new Date(standaloneYear, 0, 1);
  }
  return null;
}

// =============================================================
//  COLUMN AUTO-DETECTION
// =============================================================

/**
 * Dynamically scans the header rows (Rows 4 & 5) of the Inventory Utilization Report sheet
 * to identify the exact 0-based column indices for all sections and inventory metrics.
 * 
 * Works 100% dynamically via header text matching, making the app immune to column shifts
 * when monthly consumption columns are added, removed, or rolled over.
 */
function detectInventoryColumns(sheet) {
  const lastCol   = sheet.getLastColumn();
  const scanRows  = Math.min(6, sheet.getLastRow());
  const hData     = sheet.getRange(1, 1, scanRows, lastCol).getValues();
  const hRow4     = hData.length >= 4 ? hData[3] : [];
  const hRow5     = hData.length >= 5 ? hData[4] : [];
  const maxCols   = Math.max(hRow4.length, hRow5.length);

  const cols = { 
    dispensing_qty: -1, storage_qty: -1, warehouse_qty: -1, consignment_qty: -1,
    overall_start: -1,
    overall_total_qty: -1,
    overall_value: -1,
    overall_avg_monthly: -1,
    overall_normalized: -1,
    overall_level_days: -1,
    overall_impact_date: -1,
    overall_pending_po: -1,
    overall_ending_qty: -1,
    overall_ending_days: -1,
    overall_ending_impact_date: -1,
    overall_epa_balance: -1,
    overall_ending_epa: -1,
    overall_ending_epa_days: -1,
    overall_ending_epa_impact_date: -1
  };

  // PASS 1: Identify Section Markers in Row 4 & Row 5
  for (let c = 0; c < maxCols; c++) {
    const cell4 = String(hRow4[c] || '').trim().toUpperCase();
    const cell5 = String(hRow5[c] || '').trim().toUpperCase();
    const combined = (cell4 + ' ' + cell5).trim();

    // Section 1: Dispensing Area
    if (cols.dispensing_qty === -1) {
      if (cell4 === 'DISPENSING AREA' || (combined.includes('DISPENSING INVENTORY') && combined.includes('(QTY)')) || (combined.includes('DISPENSING') && combined.includes('VOLUME'))) {
        cols.dispensing_qty = c;
      }
    }
    // Section 2: Pharmacy Storage
    if (cols.storage_qty === -1) {
      if (cell4 === 'PHARMACY STORAGE' || (combined.includes('STORAGE INVENTORY') && combined.includes('(QTY)')) || (combined.includes('STORAGE') && combined.includes('VOLUME'))) {
        cols.storage_qty = c;
      }
    }
    // Section 3: Warehouse
    if (cols.warehouse_qty === -1) {
      if (cell4 === 'WAREHOUSE' || (combined.includes('WAREHOUSE INVENTORY') && combined.includes('(QTY)')) || (combined.includes('WAREHOUSE') && combined.includes('VOLUME'))) {
        cols.warehouse_qty = c;
      }
    }
    // Section 4: Consignment
    if (cols.consignment_qty === -1) {
      if (cell4 === 'CONSIGNMENT' || (combined.includes('CONSIGNMENT INVENTORY') && combined.includes('(QTY)')) || (combined.includes('CONSIGNMENT') && combined.includes('VOLUME'))) {
        cols.consignment_qty = c;
      }
    }

    // Section 0: Overall Start (Inventory Impact)
    if (cols.overall_start === -1) {
      if (cell4.includes('INVENTORY IMPACT') || (cell5.includes('AVERAGE MONTHLY CONSUMPTION') && (cols.dispensing_qty === -1 || c < cols.dispensing_qty))) {
        cols.overall_start = c;
      }
    }
  }

  // PASS 2: Scan columns inside the Overall / Impact / Pending / EPA section
  const scanStart = cols.overall_start !== -1 ? cols.overall_start : 10;
  const scanEnd   = cols.dispensing_qty !== -1 ? cols.dispensing_qty : maxCols;

  for (let c = scanStart; c < scanEnd; c++) {
    const cell4 = String(hRow4[c] || '').trim().toUpperCase();
    const cell5 = String(hRow5[c] || '').trim().toUpperCase();

    // 1. Average Monthly Consumption
    if (cols.overall_avg_monthly === -1 && cell5.includes('AVERAGE MONTHLY CONSUMPTION') && !cell5.includes('NORMALIZED')) {
      cols.overall_avg_monthly = c;
    }
    // 2. Average Monthly Normalized Demand
    else if (cols.overall_normalized === -1 && (cell5.includes('NORMALIZED DEMAND') || cell5.includes('AVERAGE MONTHLY NORMALIZED'))) {
      cols.overall_normalized = c;
    }
    // 3. Total Inventory Volume Qty
    else if (cols.overall_total_qty === -1 && (cell5.includes('TOTAL INVENTORY VOLUME') || cell5.includes('TOTAL INVENTORY(QTY)') || cell5.includes('TOTAL INVENTORY VOLUME (QTY)')) && !cell5.includes('ENDING')) {
      cols.overall_total_qty = c;
    }
    // 4. Inventory Value
    else if (cols.overall_value === -1 && (cell5.includes('INVENTORY') && cell5.includes('VALUE')) && !cell5.includes('ENDING') && !cell5.includes('HOLDING') && !cell4.includes('HOLDING')) {
      cols.overall_value = c;
    }
    // 5. Inventory Level Days
    else if (cols.overall_level_days === -1 && cell5.includes('INVENTORY LEVEL DAYS') && !cell5.includes('ENDING')) {
      cols.overall_level_days = c;
    }
    // 6. Date of Impact
    else if (cols.overall_impact_date === -1 && (cell5.includes('DATE OF IMPACT') || cell5.includes('IMPACT DATE')) && !cell5.includes('ENDING')) {
      cols.overall_impact_date = c;
    }
    // 7. Pending PO / CO Qty
    else if (cols.overall_pending_po === -1 && (cell5.includes('PENDING PO') || cell5.includes('PO / CO') || cell5.includes('PO/CO') || cell5.includes('QTY OF PENDING'))) {
      cols.overall_pending_po = c;
    }
    // 8. Ending Inventory Qty (Quantity on Hand + Qty of pending CO/PO)
    else if (cols.overall_ending_qty === -1 && cell5.includes('ENDING INVENTORY') && !cell5.includes('DAYS') && !cell5.includes('EPA') && !cell5.includes('IMPACT')) {
      cols.overall_ending_qty = c;
    }
    // 9. Ending Inventory Level Days (Without EPA)
    else if (cols.overall_ending_days === -1 && cell5.includes('ENDING INVENTORY LEVEL DAYS') && !cell5.includes('EPA')) {
      cols.overall_ending_days = c;
    }
    // 10. Ending Impact Date (Without EPA)
    else if (cols.overall_ending_impact_date === -1 && cell5.includes('ENDING IMPACT DATE') && !cell5.includes('EPA')) {
      cols.overall_ending_impact_date = c;
    }
    // 11. EPA Balance for Call-Off
    else if (cols.overall_epa_balance === -1 && cell5.includes('EPA') && (cell5.includes('CALL-OFF') || cell5.includes('BALANCE')) && !cell5.includes('ENDING INVENTORY') && !cell5.includes('DAYS') && !cell5.includes('IMPACT')) {
      cols.overall_epa_balance = c;
    }
    // 12. Ending Inventory with EPA
    else if (cols.overall_ending_epa === -1 && cell5.includes('ENDING INVENTORY') && cell5.includes('EPA') && !cell5.includes('DAYS') && !cell5.includes('IMPACT')) {
      cols.overall_ending_epa = c;
    }
    // 13. Ending Inventory Level Days with EPA
    else if (cols.overall_ending_epa_days === -1 && cell5.includes('ENDING INVENTORY LEVEL DAYS') && cell5.includes('EPA')) {
      cols.overall_ending_epa_days = c;
    }
    // 14. Ending Impact Date with EPA
    else if (cols.overall_ending_epa_impact_date === -1 && cell5.includes('ENDING IMPACT DATE') && cell5.includes('EPA')) {
      cols.overall_ending_epa_impact_date = c;
    }
  }

  // PASS 3: Safe relative fallback offsets anchored to overall_start
  // If any individual sub-header was missing or blank, use relative offsets from overall_start
  if (cols.overall_start !== -1) {
    const s = cols.overall_start;
    if (cols.overall_avg_monthly === -1) cols.overall_avg_monthly = s;
    if (cols.overall_normalized  === -1) cols.overall_normalized  = s + 1;
    if (cols.overall_total_qty   === -1) cols.overall_total_qty   = s + 2;
    if (cols.overall_value       === -1) cols.overall_value       = s + 3;
    if (cols.overall_level_days  === -1) cols.overall_level_days  = s + 4;
    if (cols.overall_impact_date === -1) cols.overall_impact_date = s + 5;
    if (cols.overall_pending_po  === -1) cols.overall_pending_po  = s + 7;
    if (cols.overall_ending_qty  === -1) cols.overall_ending_qty  = s + 8;
    if (cols.overall_ending_days === -1) cols.overall_ending_days = s + 9;
    if (cols.overall_ending_impact_date === -1) cols.overall_ending_impact_date = s + 10;
    if (cols.overall_epa_balance === -1) cols.overall_epa_balance = s + 11;
    if (cols.overall_ending_epa  === -1) cols.overall_ending_epa  = s + 12;
  }

  // Fallbacks for breakdown sections if headers are unmerged/unnamed
  if (cols.dispensing_qty  === -1) cols.dispensing_qty  = (cols.overall_start !== -1 ? cols.overall_start + 16 : 52);
  if (cols.storage_qty     === -1) cols.storage_qty     = cols.dispensing_qty + 7;
  if (cols.warehouse_qty   === -1) cols.warehouse_qty   = cols.storage_qty + 7;
  if (cols.consignment_qty === -1) cols.consignment_qty = cols.warehouse_qty + 7;

  Logger.log('[PharmaDash] Dynamic inventory column map: ' + JSON.stringify(cols));
  return cols;
}

/** Helper to retrieve the Near Expiring Drugs sheet dynamically by name or GID. */
function findNearExpirySheet(ss) {
  const sheets = ss.getSheets();
  // 1. Check by exact GID 2052140349 first
  for (let i = 0; i < sheets.length; i++) {
    if (String(sheets[i].getSheetId()) === '2052140349') {
      return sheets[i];
    }
  }
  // 2. Fallback: find any tab with "NEAR EXPIR" in its name (supports monthly tab renames/duplications)
  for (let i = 0; i < sheets.length; i++) {
    const nameUpper = String(sheets[i].getName() || '').toUpperCase();
    if (nameUpper.includes('NEAR EXPIR')) {
      return sheets[i];
    }
  }
  return null;
}
function getItemSheet(ss) {
  let sheet = ss.getSheetByName(SHEET_ITEMS);
  if (!sheet) {
    sheet = ss.getSheetByName('New Inventory Utilization 2025');
  }
  return sheet;
}

/**
 * Returns metadata about the Inventory Utilization Report sheet:
 * - Manual update date from Cell B2 (e.g. '10/01/2026')
 * - Automatic Google Drive file last modified timestamp
 * - Sheet URL and tab GID
 * - Calculated days elapsed and staleness indicator (default: >= 3 days)
 */
function getSheetMetadata() {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = getItemSheet(ss);
  
  let manualDateRaw = '';
  let manualDateIso = null;
  let manualDateFormatted = '';
  
  if (sheet) {
    try {
      // Cell B2 (Row 2, Column 2)
      const b2 = sheet.getRange(2, 2).getValue();
      if (b2 instanceof Date) {
        manualDateIso = b2.toISOString();
        manualDateFormatted = (b2.getMonth() + 1) + '/' + b2.getDate() + '/' + b2.getFullYear();
        manualDateRaw = manualDateFormatted;
      } else if (b2 !== null && b2 !== undefined && String(b2).trim() !== '') {
        manualDateRaw = String(b2).trim();
        const d = new Date(manualDateRaw);
        if (!isNaN(d.getTime())) {
          manualDateIso = d.toISOString();
          manualDateFormatted = (d.getMonth() + 1) + '/' + d.getDate() + '/' + d.getFullYear();
        } else {
          manualDateFormatted = manualDateRaw;
        }
      }
    } catch (e) {
      Logger.log('Error reading Cell B2: ' + e.message);
    }
  }

  let autoLastModified = null;
  try {
    const file = DriveApp.getFileById(ss.getId());
    if (file) {
      autoLastModified = file.getLastUpdated().toISOString();
    }
  } catch (e) {
    Logger.log('DriveApp getLastUpdated error: ' + e.message);
  }

  let effectiveDate = null;
  let effectiveType = 'none';

  const mTime = manualDateIso ? new Date(manualDateIso).getTime() : 0;
  const aTime = autoLastModified ? new Date(autoLastModified).getTime() : 0;

  if (mTime > 0 && mTime >= aTime) {
    effectiveDate = manualDateIso;
    effectiveType = 'manual';
  } else if (aTime > 0) {
    effectiveDate = autoLastModified;
    effectiveType = 'automatic';
  } else if (mTime > 0) {
    effectiveDate = manualDateIso;
    effectiveType = 'manual';
  }

  let daysSinceUpdate = 0;
  if (effectiveDate) {
    const diffMs = Date.now() - new Date(effectiveDate).getTime();
    daysSinceUpdate = Math.max(0, Math.floor(diffMs / (1000 * 60 * 60 * 24)));
  }

  let sheetUrl = ss.getUrl();
  if (sheet) {
    sheetUrl += '#gid=' + sheet.getSheetId();
  }

  const neSheet = findNearExpirySheet(ss);
  const neGid = neSheet ? String(neSheet.getSheetId()) : '2052140349';
  const neAsOf = neSheet && neSheet.getLastRow() >= 2 ? String(neSheet.getRange(2, 2).getValue() || '').trim() : '';

  return {
    manualDateRaw       : manualDateRaw,
    manualDateIso       : manualDateIso,
    manualDateFormatted : manualDateFormatted,
    autoLastModified    : autoLastModified,
    effectiveDate       : effectiveDate,
    effectiveType       : effectiveType,
    daysSinceUpdate     : daysSinceUpdate,
    isStale             : daysSinceUpdate >= 3,
    staleThresholdDays  : 3,
    sheetUrl            : sheetUrl,
    sheetName           : sheet ? sheet.getName() : (SHEET_ITEMS || 'Inventory Utilization Report'),
    lastRow             : sheet ? sheet.getLastRow() : 0,
    totalItems          : sheet ? Math.max(0, sheet.getLastRow() - 5) : 0,
    lastItemNo          : (sheet && sheet.getLastRow() >= 6) ? String(sheet.getRange(sheet.getLastRow(), 1).getValue()).trim() : '',
    lastItemCode        : (sheet && sheet.getLastRow() >= 6) ? String(sheet.getRange(sheet.getLastRow(), 2).getValue()).trim() : '',
    nearExpiryGid       : neGid,
    nearExpirySheetName : neSheet ? neSheet.getName() : 'NEAR EXPIRING DRUGS',
    nearExpiryAsOfDate  : neAsOf,
    serverTime          : new Date().toISOString()
  };
}

/**
 * Debug endpoint — call ?action=getSheetInfo to inspect detected columns.
 * Returns header cells, detected column indices, and sample data values.
 */
function getSheetInfo() {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = getItemSheet(ss);
  if (!sheet) return { error: 'Sheet not found: ' + SHEET_ITEMS + ' or "New Inventory Utilization 2025"' };

  function colLetter(idx) {
    let s = '', n = idx + 1;
    while (n > 0) { const r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = Math.floor((n - 1) / 26); }
    return s;
  }

  const lastCol   = sheet.getLastColumn();
  const scanRows  = Math.min(6, sheet.getLastRow());
  const hData     = sheet.getRange(1, 1, scanRows, lastCol).getValues();
  const detected  = detectInventoryColumns(sheet);

  // Collect non-empty, non-numeric header cells
  const headerCells = [];
  for (let r = 0; r < hData.length; r++) {
    for (let c = 0; c < hData[r].length; c++) {
      const v = String(hData[r][c] || '').trim();
      if (v && isNaN(v)) {
        headerCells.push({ row: r + 1, col: colLetter(c), idx: c, value: v.substring(0, 100) });
      }
    }
  }

  // Sample values from first 3 data rows using detected columns
  const dataStart = 5; // row 5 is first potential data row
  const sampleData = [];
  if (sheet.getLastRow() >= dataStart) {
    const rows = sheet.getRange(dataStart, 1, Math.min(5, sheet.getLastRow() - dataStart + 1), lastCol).getValues();
    for (const row of rows) {
      const code = String(row[1] || '').trim();
      if (code && code.toLowerCase() !== 'item code') {
        sampleData.push({
          item_code     : code,
          dispensing_col: colLetter(detected.dispensing_qty),
          dispensing_val: row[detected.dispensing_qty],
          storage_col   : colLetter(detected.storage_qty),
          storage_val   : row[detected.storage_qty],
          warehouse_col : colLetter(detected.warehouse_qty),
          warehouse_val : row[detected.warehouse_qty],
          consignment_col: colLetter(detected.consignment_qty),
          consignment_val: row[detected.consignment_qty],
        });
        if (sampleData.length >= 3) break;
      }
    }
  }

  return {
    sheetName     : SHEET_ITEMS,
    lastRow       : sheet.getLastRow(),
    lastCol       : lastCol,
    detectedCols  : detected,
    headerCells   : headerCells,
    sampleData    : sampleData,
  };
}

/** Returns all items from the Inventory Utilization Report sheet. */
function getItems() {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = getItemSheet(ss);
  if (!sheet) throw new Error('Sheet "' + SHEET_ITEMS + '" or "New Inventory Utilization 2025" not found.');

  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 5) return [];

  // ---- AUTO-DETECT location columns from sheet headers ----
  const lc = detectInventoryColumns(sheet);

  // Group all consumption columns dynamically by year AND capture ordered month/year list
  const hRow4 = sheet.getRange(4, 1, 1, lastCol).getValues()[0];
  const hRow5 = sheet.getRange(5, 1, 1, lastCol).getValues()[0];
  const colsByYear = {};
  const monthCols = [];
  const SHORT_M = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];
  const FULL_M  = ['January','February','March','April','May','June','July','August','September','October','November','December'];
  const monthScanEnd = lc.overall_start !== -1 ? lc.overall_start : lastCol;

  for (let c = 10; c < monthScanEnd; c++) {
    const val4 = hRow4[c];
    const val5 = hRow5[c];
    const date = parseHeaderDate(val4) || parseHeaderDate(val5);
    if (date) {
      const yr = date.getFullYear();
      const mo = date.getMonth();
      if (!colsByYear[yr]) colsByYear[yr] = [];
      colsByYear[yr].push(c);
      monthCols.push({
        col: c,
        year: yr,
        month: mo,
        label: SHORT_M[mo] + '-' + String(yr).slice(-2),
        fullLabel: FULL_M[mo] + ' ' + yr
      });
    }
  }

  const values = sheet.getRange(5, 1, lastRow - 4, lastCol).getValues();

  return values.map((row, idx) => {
    const noVal = String(row[0] || (idx + 1)).trim();
    let itemCode = String(row[1] || '').trim();
    const dciCode = String(row[2] || '').trim();
    const descVal = String(row[3] || '').trim();

    // Fallback if item_code is empty in Sheet: use DCI code or item sequence
    if (!itemCode && (dciCode || descVal)) {
      itemCode = dciCode || ('ITEM-' + noVal);
    }

    // Calculate annualized metrics dynamically for all detected years (2024, 2025, 2026, 2027, etc.)
    const annualMetrics = {};
    for (const yr in colsByYear) {
      const colList = colsByYear[yr];
      let yrSum = 0;
      for (let i = 0; i < colList.length; i++) {
        yrSum += safeNum(row[colList[i]]);
      }
      const count = colList.length;
      const annualQty = count === 12 ? yrSum : (count > 0 ? (yrSum / count) * 12 : 0);
      const annualVal = annualQty * safeNum(row[8]);
      annualMetrics['annual_qty_' + yr] = annualQty;
      annualMetrics['annual_val_' + yr] = annualVal;
    }

    // Build dynamic monthly consumption series across ALL present month/year columns
    const monthlyAll = monthCols.map(mc => ({
      label: mc.label,
      fullLabel: mc.fullLabel,
      year: mc.year,
      qty: safeNum(row[mc.col])
    }));
    const recent12Slice = monthlyAll.slice(-12);

    // Location inventory
    const dispensingStock  = lc.dispensing_qty  >= 0 ? safeNum(row[lc.dispensing_qty])  : 0;
    const storageStock     = lc.storage_qty     >= 0 ? safeNum(row[lc.storage_qty])     : 0;
    const warehouseStock   = lc.warehouse_qty   >= 0 ? safeNum(row[lc.warehouse_qty])   : 0;
    const consignmentStock = lc.consignment_qty >= 0 ? safeNum(row[lc.consignment_qty]) : 0;

    // OVERALL stats
    const totalStock = lc.overall_total_qty >= 0 ? safeNum(row[lc.overall_total_qty]) : 0;

    return {
      no                           : String(row[0] || (idx + 1)),
      item_code                    : itemCode,
      dci_code                     : String(row[2] || '').trim(),
      status                       : String(row[2] || '').trim(),
      description                  : String(row[3] || '').trim(),
      generic_name                 : String(row[4] || '').trim(),
      pharmacy_category            : String(row[5] || '').trim(),
      pharmacologic_category       : String(row[6] || '').trim(),
      unit_of_measure              : String(row[7] || '').trim(),
      unit_cost                    : safeNum(row[8]),
      acquisition_price            : safeNum(row[8]),
      selling_price                : safeNum(row[9]),
      avg_monthly_consumption      : safeNum(row[lc.overall_avg_monthly]),
      avg_monthly_normalized_demand: safeNum(row[lc.overall_normalized]),
      total_inventory_qty          : totalStock,
      inventory_value_php          : safeNum(row[lc.overall_value]),
      inventory_level_days         : safeNum(row[lc.overall_level_days]),
      date_of_impact               : lc.overall_impact_date >= 0 ? formatDate(row[lc.overall_impact_date]) : '',
      pending_po_co_qty            : safeNum(row[lc.overall_pending_po]),
      ending_inventory_qty         : safeNum(row[lc.overall_ending_qty]),
      ending_inventory_level_days  : safeNum(row[lc.overall_ending_days]),
      ending_impact_date           : lc.overall_ending_impact_date >= 0 ? formatDate(row[lc.overall_ending_impact_date]) : '',
      epa_balance                  : safeNum(row[lc.overall_epa_balance]),
      epa_cy2026_balance           : safeNum(row[lc.overall_epa_balance]),
      ending_with_epa_qty          : safeNum(row[lc.overall_ending_epa]),
      ending_inv_with_epa_qty      : safeNum(row[lc.overall_ending_epa]),

      // Preserve standard fields and spread dynamic annual metrics
      ...annualMetrics,
      annual_qty_2025              : annualMetrics['annual_qty_2025'] || 0,
      annual_val_2025              : annualMetrics['annual_val_2025'] || 0,
      annual_qty_2026              : annualMetrics['annual_qty_2026'] || 0,
      annual_val_2026              : annualMetrics['annual_val_2026'] || 0,
 
      dispensing_inventory_qty     : dispensingStock,
      storage_inventory_qty        : storageStock,
      warehouse_inventory_qty      : warehouseStock,
      consignment_inventory_qty    : consignmentStock,
      monthly_consumption          : recent12Slice.map(m => m.qty),
      monthly_consumption_labels   : recent12Slice.map(m => m.label),
      monthly_consumption_full_labels: recent12Slice.map(m => m.fullLabel),
      monthly_consumption_all      : monthlyAll,
      rank                         : String(row[0] || '')
    };
  }).filter(item =>
    item.item_code !== '' &&
    item.item_code.toLowerCase() !== 'item code' &&
    !item.item_code.toLowerCase().startsWith('note')
  );
}

/** Returns all reorder records from the Reorders sheet. */
function getReorders() {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_REORDERS);
  if (!sheet) {
    try {
      recalculateReorders();
      sheet = ss.getSheetByName(SHEET_REORDERS);
    } catch (e) {
      Logger.log('[PharmaDash] getReorders notice: ' + e.message);
      return [];
    }
  }
  if (!sheet) return [];
  
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  
  return sheetToJSON(sheet);
}

/** Returns all near-expiring drug records dynamically from the NEAR EXPIRING DRUGS sheet tab. */
function getNearExpiring() {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = findNearExpirySheet(ss);
  if (!sheet) return { asOfDate: '', gid: '2052140349', tiers: [], items: [] };

  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 5) return { asOfDate: '', gid: String(sheet.getSheetId()), tiers: [], items: [] };

  const rows = sheet.getRange(1, 1, lastRow, lastCol).getValues();
  let asOfDate = '';
  for (let r = 0; r < Math.min(5, rows.length); r++) {
    for (let c = 0; c < rows[r].length; c++) {
      const v = String(rows[r][c] || '').trim();
      if (v.toLowerCase().includes('as of')) {
        asOfDate = v;
        break;
      }
    }
    if (asOfDate) break;
  }

  let headerIdx = 3;
  const cols = {
    no: 0, item_code: 1, description: 2, total_qty: 3, expiration_date: 4,
    dispensing_qty: 6, storage_qty: 7, warehouse_qty: 8, loc_total: 9,
    audit_note: 10, impact_date: 11, end_users: 12, status: 13,
    gl_note: 14, followup_note: 15, extra_note: 16
  };

  for (let r = 0; r < Math.min(10, rows.length); r++) {
    const rowUpper = rows[r].map(x => String(x || '').trim().toUpperCase());
    if (rowUpper.some(x => x.includes('ITEM DESCRIPTION') || x.includes('EXPIRATION DATE'))) {
      headerIdx = r;
      rowUpper.forEach((h, c) => {
        if (h === 'NO.' || h === 'NO' || h === '#') cols.no = c;
        else if (h.includes('ITEM CODE') || h.includes('DCI CODE')) cols.item_code = c;
        else if (h.includes('DESCRIPTION')) cols.description = c;
        else if (h.includes('TOTAL STOCK') || h.includes('STOCKS ON HAND')) cols.total_qty = c;
        else if (h.includes('EXPIRATION')) cols.expiration_date = c;
        else if (h.includes('DISPENSING')) cols.dispensing_qty = c;
        else if (h.includes('STORAGE')) cols.storage_qty = c;
        else if (h.includes('WAREHOUSE')) cols.warehouse_qty = c;
        else if (h === 'TOTAL') cols.loc_total = c;
        else if (h.includes('IMPACT DATE')) cols.impact_date = c;
        else if (h.includes('END-USER') || h.includes('END USER') || h.includes('REQUESTING')) cols.end_users = c;
        else if (h === 'STATUS' || h.includes('DISPOSITION')) cols.status = c;
      });
      break;
    }
  }

  let currentTier = 'EXPIRING WITHIN 3 MONTHS';
  const tiers = [];
  const items = [];
  let seqId = 0;

  for (let r = headerIdx + 1; r < rows.length; r++) {
    const row = rows[r];
    if (!row || row.every(cell => String(cell || '').trim() === '')) continue;

    const c1 = String(row[cols.item_code] || '').trim();
    const c2 = String(row[cols.description] || '').trim();
    const expRaw = formatDate(row[cols.expiration_date]);
    const c1Upper = c1.toUpperCase();
    const c2Upper = c2.toUpperCase();

    if ((c1Upper.includes('EXPIRING WITHIN') || c2Upper.includes('EXPIRING WITHIN') || c1Upper.includes('ALREADY EXPIRED')) && !expRaw) {
      currentTier = c1Upper.includes('EXPIR') ? c1Upper : c2Upper;
      if (!tiers.includes(currentTier)) tiers.push(currentTier);
      continue;
    }

    const noVal = String(row[cols.no] || '').trim();
    if ((noVal.toUpperCase() === 'NO.' || noVal.toUpperCase() === 'NO') && (c1Upper.includes('EXPIR') || !c2)) {
      if (c1Upper.includes('EXPIR')) {
        currentTier = c1Upper;
        if (!tiers.includes(currentTier)) tiers.push(currentTier);
      }
      continue;
    }

    const totQty = safeNum(row[cols.total_qty]);
    if (!c1 && !expRaw && totQty <= 0) continue;

    if (!tiers.includes(currentTier)) tiers.push(currentTier);
    seqId++;

    items.push({
      id: seqId,
      no: noVal || String(seqId),
      item_code: c1,
      description: c2,
      total_qty: totQty,
      dispensing_qty: safeNum(row[cols.dispensing_qty]),
      storage_qty: safeNum(row[cols.storage_qty]),
      warehouse_qty: safeNum(row[cols.warehouse_qty]),
      expiration_date: expRaw,
      horizon_tier: currentTier,
      audit_note: String(row[cols.audit_note] || '').trim(),
      impact_date: formatDate(row[cols.impact_date]),
      requesting_end_users: String(row[cols.end_users] || '').trim(),
      status: String(row[cols.status] || '').trim(),
      gl_note: String(row[cols.gl_note] || '').trim(),
      followup_note: String(row[cols.followup_note] || '').trim(),
      extra_note: String(row[cols.extra_note] || '').trim()
    });
  }

  return {
    asOfDate: asOfDate,
    gid: String(sheet.getSheetId()),
    sheetName: sheet.getName(),
    tiers: tiers,
    totalItems: items.length,
    items: items
  };
}

/** Returns pallet locator records from the Locator sheet or Google Sheet CSV export. */
function getLocatorData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName('Locator') || ss.getSheetByName('Map Locator');
  if (sheet) {
    return sheetToJSON(sheet);
  }
  try {
    const url = 'https://docs.google.com/spreadsheets/d/1Nyzo7WCS90_t88Pz0wQ35sx4sBN-SSSVFSsLHc9d21w/export?format=csv&gid=0';
    const res = UrlFetchApp.fetch(url);
    const csv = Utilities.parseCsv(res.getContentText());
    if (csv.length < 2) return [];
    const headers = csv[0].map(h => String(h).trim().toLowerCase());
    const itemCodeIdx = headers.indexOf('item code');
    const dciIdx      = headers.indexOf('dci code');
    const descIdx     = headers.indexOf('item description');
    const locIdx      = headers.indexOf('location');

    return csv.slice(1).map(row => ({
      item_code:   itemCodeIdx >= 0 ? String(row[itemCodeIdx]).trim() : '',
      dci_code:    dciIdx      >= 0 ? String(row[dciIdx]).trim()      : '',
      description: descIdx     >= 0 ? String(row[descIdx]).trim()     : '',
      location:    locIdx      >= 0 ? String(row[locIdx]).trim()      : ''
    })).filter(r => r.item_code);
  } catch (e) {
    Logger.log('Locator fetch error: ' + e.message);
    return [];
  }
}

/** Looks up a user by email from the Users sheet. Returns role info. */
function getUser(email) {
  if (!email) return { error: 'Email required.' };
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_USERS);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_USERS);
    sheet.appendRow(['email', 'role', 'name', 'active']);
    sheet.appendRow(['admin@pharma.gov.ph', 'Admin', 'Admin User', true]);
    sheet.appendRow(['dispensing@pharma.gov.ph', 'Dispensing', 'Dispensing Staff', true]);
    sheet.appendRow(['storage@pharma.gov.ph', 'Storage', 'Storage Staff', true]);
  }

  const data    = sheet.getDataRange().getValues();
  const headers = data[0].map(h => String(h).trim().toLowerCase());
  const emailIdx  = headers.indexOf('email');
  const roleIdx   = headers.indexOf('role');
  const nameIdx   = headers.indexOf('name');
  const activeIdx = headers.indexOf('active');

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (String(row[emailIdx]).trim().toLowerCase() === email.toLowerCase()) {
      if (activeIdx >= 0 && !row[activeIdx]) return { error: 'Account inactive.' };
      return {
        email:  String(row[emailIdx]),
        role:   String(row[roleIdx]),
        name:   nameIdx >= 0 ? String(row[nameIdx]) : email,
        active: activeIdx >= 0 ? Boolean(row[activeIdx]) : true,
      };
    }
  }
  return { error: 'User not found.' };
}

/** Returns aggregate statistics for the dashboard. */
function getStats() {
  const items    = getItems();
  const reorders = getReorders();

  const total    = items.length;
  
  // Gated to monitored categories (Medicine Regular + Consignment)
  const monitored = items.filter(it => {
    const cat = String(it.pharmacy_category || '').toLowerCase();
    return cat === 'medicine regular' || cat.includes('consig');
  });
  
  const outofstock = monitored.filter(it => parseFloat(it.total_inventory_qty || 0) <= 0).length;
  const critical   = monitored.filter(it => { const q = parseFloat(it.total_inventory_qty || 0); const d = stockDays(it); return q > 0 && d < 30; }).length;
  const low        = monitored.filter(it => { const q = parseFloat(it.total_inventory_qty || 0); const d = stockDays(it); return q > 0 && d >= 30 && d < 60; }).length;
  const normal     = monitored.filter(it => { const q = parseFloat(it.total_inventory_qty || 0); const d = stockDays(it); return q > 0 && d >= 60 && d < 120; }).length;
  const overstock  = monitored.filter(it => { const q = parseFloat(it.total_inventory_qty || 0); const d = stockDays(it); return q > 0 && d >= 120; }).length;
  
  const pending   = items.filter(it => parseFloat(it.pending_po_co_qty || 0) > 0).length;

  // Category breakdown
  const catMap = {};
  items.forEach(it => {
    const cat = it.pharmacologic_category || 'Other';
    catMap[cat] = (catMap[cat] || 0) + 1;
  });

  return {
    total, outofstock, critical, low, normal, overstock, pending,
    categories: catMap,
    reorderCount: reorders.length,
    lastUpdated: new Date().toISOString(),
  };
}

// =============================================================
//  UPDATERS
// =============================================================

/** Updates inventory quantity for an item. */
function updateInventory(params) {
  const { item_code, field, value, updated_by } = params;
  if (!item_code || !field || value === undefined) return { error: 'Missing parameters.' };

  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = getItemSheet(ss);
  if (!sheet) return { error: 'Inventory sheet not found.' };
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  
  const headers = sheet.getRange(4, 1, 1, lastCol).getValues()[0].map(h => String(h).trim());
  const colIdx  = headers.indexOf(field);

  if (colIdx < 0)  return { error: `Column "${field}" not found.` };
  
  const data = sheet.getRange(5, 1, lastRow - 4, lastCol).getValues();

  for (let i = 0; i < data.length; i++) {
    if (String(data[i][1]).trim() === String(item_code).trim()) {
      const oldVal = data[i][colIdx];
      sheet.getRange(i + 5, colIdx + 1).setValue(value);
      logAction(ss, { action: 'updateInventory', item_code, field, oldVal, newVal: value, updated_by });
      return { success: true, item_code, field, newValue: value };
    }
  }
  return { error: 'Item not found: ' + item_code };
}


/** Adds a new user to the Users sheet. */
function addUser(params) {
  const { email, role, name, added_by } = params;
  if (!email || !role) return { error: 'Email and role are required.' };
  const validRoles = ['Admin', 'Dispensing', 'Storage'];
  if (!validRoles.includes(role)) return { error: `Invalid role. Must be one of: ${validRoles.join(', ')}` };

  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_USERS) || ss.insertSheet(SHEET_USERS);

  // Ensure headers exist
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(['email', 'role', 'name', 'active', 'created_at']);
  }

  // Check if user already exists
  const existing = getUser(email);
  if (!existing.error) return { error: 'User already exists.' };

  sheet.appendRow([email, role, name || email, true, new Date().toISOString()]);
  logAction(ss, { action: 'addUser', email, role, added_by });
  return { success: true, email, role, name: name || email };
}

/** Updates a user's role or active status. */
function updateUser(params) {
  const { email, role, active, updated_by } = params;
  if (!email) return { error: 'Email required.' };

  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_USERS);
  if (!sheet) return { error: 'Users sheet not found.' };

  const data    = sheet.getDataRange().getValues();
  const headers = data[0].map(h => String(h).trim().toLowerCase());
  const emailIdx  = headers.indexOf('email');
  const roleIdx   = headers.indexOf('role');
  const activeIdx = headers.indexOf('active');

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][emailIdx]).toLowerCase() === email.toLowerCase()) {
      if (role   !== undefined && roleIdx   >= 0) sheet.getRange(i+1, roleIdx+1).setValue(role);
      if (active !== undefined && activeIdx >= 0) sheet.getRange(i+1, activeIdx+1).setValue(active);
      logAction(ss, { action: 'updateUser', email, role, active, updated_by });
      return { success: true };
    }
  }
  return { error: 'User not found.' };
}

// =============================================================
//  DATA IMPORT — Run this ONCE to seed data from JSON
//  Paste items.json and reorders.json content into the variables
//  below, then run importAllData() from the Apps Script editor.
// =============================================================

function importAllData() {
  // INSTRUCTIONS:
  // 1. Open Apps Script editor (Extensions > Apps Script)
  // 2. Paste the contents of items.json into the ITEMS_JSON variable below
  // 3. Paste the contents of reorders.json into the REORDERS_JSON variable below
  // 4. Click Run > importAllData
  // 5. Grant permissions when prompted
  // 6. Check your Google Sheet — data will be populated!

  const ITEMS_JSON    = '[]'; // <-- PASTE items.json content here
  const REORDERS_JSON = '[]'; // <-- PASTE reorders.json content here

  const items    = JSON.parse(ITEMS_JSON);
  const reorders = JSON.parse(REORDERS_JSON);

  if (items.length === 0)    { Logger.log('⚠️ No items to import. Did you paste items.json?'); }
  if (reorders.length === 0) { Logger.log('⚠️ No reorders to import. Did you paste reorders.json?'); }

  importSheet(SHEET_ITEMS,    items);
  importSheet(SHEET_REORDERS, reorders);
  importUsersSheet();

  Logger.log('✅ Import complete!');
  Logger.log(`   Items: ${items.length}`);
  Logger.log(`   Reorders: ${reorders.length}`);
}

function importSheet(sheetName, records) {
  if (!records || records.length === 0) return;
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  let sheet   = ss.getSheetByName(sheetName);
  if (!sheet) sheet = ss.insertSheet(sheetName);
  else        sheet.clearContents();

  const headers = Object.keys(records[0]);
  const rows    = records.map(r => headers.map(h => r[h] !== null && r[h] !== undefined ? r[h] : ''));

  // Write headers
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);

  // Style headers
  const headerRange = sheet.getRange(1, 1, 1, headers.length);
  headerRange.setBackground('#1a2235');
  headerRange.setFontColor('#06b6d4');
  headerRange.setFontWeight('bold');
  headerRange.setFontSize(10);

  // Write data in chunks (avoids timeout for large datasets)
  const CHUNK = 500;
  for (let i = 0; i < rows.length; i += CHUNK) {
    const chunk = rows.slice(i, i + CHUNK);
    sheet.getRange(i + 2, 1, chunk.length, headers.length).setValues(chunk);
    SpreadsheetApp.flush();
    Utilities.sleep(200); // small pause to avoid rate limits
    Logger.log(`  Wrote rows ${i+1}–${Math.min(i+CHUNK, rows.length)} of ${rows.length} to "${sheetName}"`);
  }

  // Freeze header row and auto-resize
  sheet.setFrozenRows(1);
  sheet.autoResizeColumns(1, headers.length);
  Logger.log(`✅ Imported ${rows.length} records to "${sheetName}"`);
}

function importUsersSheet() {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  let sheet   = ss.getSheetByName(SHEET_USERS);
  if (!sheet) sheet = ss.insertSheet(SHEET_USERS);
  else        sheet.clearContents();

  const headers = ['email', 'role', 'name', 'active', 'created_at'];
  const rows = [
    ['admin@pharma.gov.ph',      'Admin',      'Admin User',       true,  new Date().toISOString()],
    ['dispensing@pharma.gov.ph', 'Dispensing', 'Dispensing Staff', true,  new Date().toISOString()],
    ['storage@pharma.gov.ph',    'Storage',    'Storage Staff',    true,  new Date().toISOString()],
  ];

  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.getRange(2, 1, rows.length, headers.length).setValues(rows);
  sheet.setFrozenRows(1);

  // Style it
  const headerRange = sheet.getRange(1, 1, 1, headers.length);
  headerRange.setBackground('#1a2235');
  headerRange.setFontColor('#06b6d4');
  headerRange.setFontWeight('bold');

  Logger.log(`✅ Users sheet created with ${rows.length} demo users.`);
}

// =============================================================
//  UTILITIES
// =============================================================

/** Converts a sheet's data range into an array of plain objects. */
function sheetToJSON(sheet) {
  const data    = sheet.getDataRange().getValues();
  if (data.length < 2) return [];
  const headers = data[0].map(h => String(h).trim());
  return data.slice(1).map(row => {
    const obj = {};
    headers.forEach((h, i) => { obj[h] = row[i] !== '' ? row[i] : null; });
    return obj;
  });
}

/** Calculates inventory level days from an item object. */
function stockDays(item) {
  return parseFloat(item.inventory_level_days || item['inventory_level_days'] || 0);
}

/** Writes an entry to the AuditLog sheet. */
function logAction(ss, details) {
  try {
    let log = ss.getSheetByName(SHEET_LOG);
    if (!log) {
      log = ss.insertSheet(SHEET_LOG);
      log.appendRow(['timestamp', 'action', 'details']);
    }
    log.appendRow([new Date().toISOString(), details.action, JSON.stringify(details)]);
  } catch (e) {
    Logger.log('Audit log error: ' + e.message);
  }
}

// =============================================================
//  TRIGGER SETUP — Run once to enable scheduled recalculation
// =============================================================

/**
 * Run this once from the Apps Script editor to set up a daily
 * trigger that recalculates reorder quantities automatically.
 */
function setupTriggers() {
  // Delete existing triggers first
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  // Add daily recalculation at 6:00 AM
  ScriptApp.newTrigger('recalculateReorders')
    .timeBased()
    .everyDays(1)
    .atHour(6)
    .create();
  Logger.log('✅ Daily recalculation trigger set for 6:00 AM.');
}

/**
 * Recalculates reorder quantities for all items and updates the Reorders sheet.
 * Formula: ROP = (Avg Monthly Consumption × 3 months) + (6-month safety stock) − stock on hand
 */
function recalculateReorders() {
  const items = getItems();
  const reorders = items.map(it => {
    const avg   = parseFloat(it.avg_monthly_normalized_demand || it.avg_monthly_consumption || 0);
    const stock = parseFloat(it.total_inventory_qty || 0);
    const rop6  = Math.max(0, Math.round(avg * 3 + avg * 6 - stock));
    const rop1  = Math.max(0, Math.round(avg * 3 + avg * 1 - stock));
    const days  = avg > 0 ? Math.round((stock / avg) * 30) : 0;
    const status= stock <= 0 ? 'Out of Stock' : (days < 30 ? 'Critical' : (days < 60 ? 'Low' : (days < 120 ? 'Normal' : 'Over Stock')));

    return {
      item_code:                     it.item_code || '',
      description:                   it.description || '',
      pharmacologic_category:        it.pharmacologic_category || '',
      pharmacy_category:             it.pharmacy_category || '',
      unit_of_measure:               it.unit_of_measure || '',
      avg_monthly_consumption:       it.avg_monthly_consumption || 0,
      avg_monthly_normalized_demand: avg,
      total_inventory_qty:           stock,
      inventory_level_days:          days,
      stock_status:                  status,
      reorder_qty_6mo_safety:        rop6,
      reorder_qty_1mo_safety:        rop1,
      pending_po_call_off:           it.pending_po_co_qty || 0,
      remarks:                       rop6 > 0 ? 'Request in full' : '',
      calculated_at:                 new Date().toISOString(),
    };
  }).filter(r => r.reorder_qty_6mo_safety > 0)
    .sort((a,b) => a.inventory_level_days - b.inventory_level_days);

  importSheet(SHEET_REORDERS, reorders);
  Logger.log(`✅ Recalculated reorders: ${reorders.length} items need replenishment.`);
}

// =============================================================
//  NEAR EXPIRY NOTIFICATIONS (4 Room Sheets + Main Sheet Stocks)
// =============================================================
const NEAR_EXPIRY_SOURCES = [
  { key: 'warehouse',   label: 'Warehouse',   id: '1Cu3Z8zaCoSjR9E4KlgjaiaFPtDSFHCZmvouSP2jbYPw', tab: 'Sheet1' },
  { key: 'storage',     label: 'Storage',     id: '1PJSlKBUd_iarps6IHYvNt1SpWXmvjIlV2OZ929kxbyM', tab: 'Sheet1' },
  { key: 'consignment', label: 'Consignment', id: '1mfhx0nxl7qQXvsuXm6KbOwaSd1Wj8r-Wwvnz9p5ngTs', tab: 'Sheet1' },
  { key: 'dispensing',  label: 'Dispensing',  id: '1bQinxgcsf6CE0liAXf2U08ZPE38vMXL-CmLdLhmn4G8', tab: 'Sheet1' }
];

function parseExpiryDateSafe(val) {
  if (!val) return null;
  if (val instanceof Date && !isNaN(val.getTime())) return val;
  const s = String(val).trim();
  if (!s || s === '-' || s === '—') return null;

  // 1. DD/MM/YYYY or MM/DD/YYYY (e.g. 30/06/2029 or 6/30/2029)
  const dmy = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})$/);
  if (dmy) {
    let a = parseInt(dmy[1], 10);
    let b = parseInt(dmy[2], 10);
    let y = parseInt(dmy[3], 10);
    if (y < 100) y += 2000;
    // If first part > 12 it's definitely DD/MM/YYYY; if second part > 12 it's MM/DD/YYYY
    let d, m;
    if (a > 12) { d = a; m = b; }
    else if (b > 12) { d = b; m = a; }
    else { d = a; m = b; } // default DD/MM/YYYY (PH sheet format)
    const dt = new Date(y, m - 1, d);
    return isNaN(dt.getTime()) ? null : dt;
  }

  // 2. YYYY-MM-DD
  const ymd = s.match(/^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})$/);
  if (ymd) {
    const dt = new Date(parseInt(ymd[1], 10), parseInt(ymd[2], 10) - 1, parseInt(ymd[3], 10));
    return isNaN(dt.getTime()) ? null : dt;
  }

  // 3. Mon-YY or Mon-YYYY (e.g. "Feb-29" = Feb 2029, "Mar-28" = Mar 2028) -> LAST day of that month!
  const my = s.match(/^([A-Za-z]{3,})[\s\-\/]+(\d{2,4})$/);
  if (my) {
    const MONTHS = ['jan','feb','mar','apr','may','jun','jul','aug','sep','oct','nov','dec'];
    const mKey = my[1].toLowerCase().slice(0, 3);
    const mIdx = MONTHS.indexOf(mKey);
    if (mIdx !== -1) {
      let y = parseInt(my[2], 10);
      if (y < 100) y += 2000;
      // Day 0 of next month = exact last day of mIdx (handles leap years like Feb 2028 -> 29!)
      return new Date(y, mIdx + 1, 0);
    }
  }

  // 4. DD-Mon (missing year, e.g. "31-Oct") -> assume current or next year
  const dm = s.match(/^(\d{1,2})[\s\-]([A-Za-z]{3,})$/);
  if (dm) {
    const now = new Date();
    let dt = new Date(dm[2] + ' ' + dm[1] + ', ' + now.getFullYear());
    if (!isNaN(dt.getTime())) {
      if (dt.getTime() < now.getTime() - 1000 * 60 * 60 * 24 * 60) {
        dt = new Date(dm[2] + ' ' + dm[1] + ', ' + (now.getFullYear() + 1));
      }
      return dt;
    }
  }

  // 5. Native JS parse (handles "Jun 30, 2029", "31-Oct-2028", "Oct 2027", etc.)
  const dt = new Date(s);
  return isNaN(dt.getTime()) ? null : dt;
}

/**
 * Pulls ONLY Expiry Date & Batch metadata from the 4 room sheets,
 * and joins authoritative Stock Quantity & Impact metrics from the Main Sheet (Col AM).
 */
function getNearExpiryNotifications() {
  const mainItems = getItems();
  const mainMap = {};
  mainItems.forEach(it => {
    const ic = String(it.item_code || '').trim().toUpperCase();
    const dc = String(it.dci_code || '').trim().toUpperCase();
    if (ic) mainMap[ic] = it;
    if (dc && !mainMap[dc]) mainMap[dc] = it;
  });

  const today = new Date();
  today.setHours(0, 0, 0, 0);
  const MS_DAY = 1000 * 60 * 60 * 24;

  const items = [];
  const allBatches = [];
  const allBatchMap = {};
  const countsBySource = { warehouse: 0, storage: 0, consignment: 0, dispensing: 0 };
  const countsByTier = { expired: 0, critical_3m: 0, warning_6m: 0, watch_9m: 0 };
  const sourceErrors = {};
  const diag = {};

  NEAR_EXPIRY_SOURCES.forEach(src => {
    try {
      const ss = SpreadsheetApp.openById(src.id);
      const sheet = ss.getSheetByName(src.tab) || ss.getSheets()[0];
      if (!sheet) throw new Error('Tab not found: ' + src.tab);
      const lastRow = sheet.getLastRow();
      if (lastRow < 2) return;
      const lastCol = Math.min(10, sheet.getLastColumn());
      const rows = sheet.getRange(2, 1, lastRow - 1, lastCol).getDisplayValues();
      const d = { totalRows: rows.length, loaded: 0, zeroQty: 0, hasDateOut: 0, badExp: 0, noCode: 0, sampleBadExp: '' };
      diag[src.key] = d;

      rows.forEach(row => {
        const itemCode = String(row[0] || '').trim();
        const desc     = String(row[1] || '').trim();
        const brand    = String(row[2] || '').trim();
        const uom      = String(row[3] || '').trim();
        const sheetQty = safeNum(row[4]);
        const expRaw   = String(row[5] || '').trim();
        const dateOutRaw = String(row[7] || '').trim();
        const dateOut  = (dateOutRaw === '-' || dateOutRaw === '—') ? '' : dateOutRaw;
        const batchId  = String(row[8] || '').trim();
        const remarks  = lastCol >= 10 ? String(row[9] || '').trim() : '';

        if (!itemCode && !desc) { d.noCode++; return; }
        if (dateOut) d.hasDateOut++; // Track partial stock-outs, do NOT skip if sheetQty > 0!
        if (sheetQty <= 0 && !expRaw) { d.zeroQty++; return; }

        const expDate = parseExpiryDateSafe(expRaw);
        const daysLeft = expDate ? Math.round((expDate.getTime() - today.getTime()) / MS_DAY) : 9999;
        const expFormatted = expDate
          ? Utilities.formatDate(expDate, Session.getScriptTimeZone() || 'Asia/Manila', 'MMM dd, yyyy')
          : (expRaw || 'No Expiry');
        if (!expDate && sheetQty > 0) {
          d.badExp++;
          if (!d.sampleBadExp) d.sampleBadExp = itemCode + ':' + (expRaw || '(blank)');
        }

        // Always record into allBatches (NO 9-month cutoff & NO silent drops for active qty > 0)
        // Include ALL categories: Regular (DMR), Consignment (DMC), EP (DMEP), Donation (DMDON)
        const icUpper = itemCode.toUpperCase();
        const mainItemAll = mainMap[icUpper] || null;
        if (sheetQty > 0) {
          d.loaded++;
          const allKey = [
            src.key,
            icUpper,
            brand.trim().toLowerCase(),
            expFormatted.toUpperCase()
          ].join('|');
          const exAll = allBatchMap[allKey];
          if (exAll) {
            exAll.sheet_qty += sheetQty;
            exAll.area_qty = exAll.sheet_qty;
            exAll.total_qty = exAll.sheet_qty;
            exAll.batch_count = (exAll.batch_count || 1) + 1;
            if (batchId && exAll.batch_ids.indexOf(batchId) === -1) exAll.batch_ids.push(batchId);
            exAll.batch_id = exAll.batch_ids.join(', ');
          } else {
            const bEntry = {
              source: src.key,
              source_label: src.label,
              item_code: itemCode,
              dci_code: mainItemAll ? (mainItemAll.dci_code || itemCode) : itemCode,
              item_description: desc || (mainItemAll ? mainItemAll.description : ''),
              brand_name: brand,
              expiration_date: expFormatted,
              expiry_date: expFormatted,
              days_left: daysLeft,
              sheet_qty: sheetQty,
              area_qty: sheetQty,
              total_qty: sheetQty,
              batch_count: 1,
              batch_id: batchId,
              batch_ids: batchId ? [batchId] : [],
              remarks: remarks
            };
            allBatchMap[allKey] = bEntry;
            allBatches.push(bEntry);
          }
        }

        if (!expDate) return; // Strict valid date required for urgent Near Expiry alert queue

        let tier = '';
        let tierLabel = '';
        if (daysLeft < 0) {
          tier = 'expired';
          tierLabel = 'Expired';
        } else if (daysLeft <= 90) {
          tier = 'critical_3m';
          tierLabel = 'Within 3 Months';
        } else if (daysLeft <= 180) {
          tier = 'warning_6m';
          tierLabel = 'Within 6 Months';
        } else if (daysLeft <= 270) {
          tier = 'watch_9m';
          tierLabel = 'Within 9 Months';
        } else {
          return; // Beyond 9-month notification horizon (still included in allBatches!)
        }

        // Join authoritative stock quantity & impact metrics from Main Sheet (Col AM)
        const mainItem = mainMap[itemCode.toUpperCase()] || null;
        const mainStock = mainItem ? safeNum(mainItem.total_inventory_qty) : 0;
        if (mainStock <= 0) return; // Skip items with 0/negative stock in Main Sheet

        const groupKey = [
          src.key,
          itemCode.toUpperCase(),
          brand.trim().toLowerCase(),
          expFormatted.toUpperCase()
        ].join('|');

        if (!items._groupMap) items._groupMap = {};
        const existing = items._groupMap[groupKey];
        if (existing) {
          existing.sheet_qty += sheetQty;
          existing.area_qty = existing.sheet_qty;
          const mergedTotal = existing.sheet_qty > 0 ? existing.sheet_qty : existing.main_sheet_qty;
          existing.total_qty = mergedTotal;
          existing.total_stocks = mergedTotal;
          existing.total_stocks_on_hand = mergedTotal;
          existing.batch_count = (existing.batch_count || 1) + 1;
          if (batchId && existing.batch_ids.indexOf(batchId) === -1) existing.batch_ids.push(batchId);
          existing.batch_id = existing.batch_ids.join(', ');
          if (remarks && existing.remarks.indexOf(remarks) === -1) {
            existing.remarks = existing.remarks ? (existing.remarks + ' | ' + remarks) : remarks;
          }
          return;
        }

        const entry = {
          no: items.length + 1,
          source: src.key,
          source_label: src.label,
          item_code: itemCode,
          dci_code: mainItem ? (mainItem.dci_code || itemCode) : itemCode,
          item_description: desc || (mainItem ? mainItem.description : ''),
          description: desc || (mainItem ? mainItem.description : ''),
          brand_name: brand,
          uom: uom || (mainItem ? mainItem.unit_of_measure : ''),
          batch_id: batchId,
          batch_ids: batchId ? [batchId] : [],
          batch_count: 1,
          expiry_date: expFormatted,
          expiration_date: expFormatted,
          days_left: daysLeft,
          tier: tier,
          horizon_tier: tier,
          tier_label: tierLabel,
          expiry_tier: tierLabel,
          expiry_tier_months: (tier === 'warning_6m' ? 6 : (tier === 'watch_9m' ? 9 : 3)),
          total_qty: sheetQty > 0 ? sheetQty : mainStock,
          total_stocks: sheetQty > 0 ? sheetQty : mainStock,
          total_stocks_on_hand: sheetQty > 0 ? sheetQty : mainStock,
          sheet_qty: sheetQty,
          area_qty: sheetQty,
          main_sheet_qty: mainStock,
          inventory_value_php: mainItem ? safeNum(mainItem.inventory_value_php) : 0,
          estimated_value_php: mainItem ? safeNum(mainItem.inventory_value_php) : 0,
          inventory_level_days: mainItem ? safeNum(mainItem.inventory_level_days) : 0,
          impact_date: mainItem ? (mainItem.date_of_impact || '') : '',
          status: remarks || tierLabel,
          remarks: remarks,
          requesting_end_users: src.label
        };
        items._groupMap[groupKey] = entry;
        items.push(entry);
        countsBySource[src.key] = (countsBySource[src.key] || 0) + 1;
        countsByTier[tier] = (countsByTier[tier] || 0) + 1;
      });
    } catch (err) {
      sourceErrors[src.key] = err.message;
    }
  });

  delete items._groupMap;
  items.sort((a, b) => a.days_left - b.days_left);
  items.forEach((it, idx) => { it.no = idx + 1; });

  return {
    asOfDate: 'Live 4-Sheet Sync (' + Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Manila', 'MMM dd, yyyy') + ')',
    items: items,
    allBatches: allBatches,
    countsBySource: countsBySource,
    countsByTier: countsByTier,
    tiers: countsByTier,
    sourceErrors: sourceErrors,
    diag: diag
  };
}

/** One-click diagnostic you can run inside Apps Script Editor to inspect Consignment rows. */
function debugConsignment() {
  const res = getNearExpiryNotifications();
  Logger.log('DIAG: ' + JSON.stringify(res.diag, null, 2));
  Logger.log('ERRORS: ' + JSON.stringify(res.sourceErrors));
  Logger.log('TOTAL allBatches: ' + res.allBatches.length);
  const dmc = res.allBatches.filter(b => b.item_code === 'DMC001114' || b.item_code === 'DMC001032');
  Logger.log('DMC001114 & DMC001032 in allBatches: ' + JSON.stringify(dmc, null, 2));
}

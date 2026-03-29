// // ============================================================
// //  MARKHOR — Contact Sync from Google Drive
// //  Version : 1.5.0
// //  Changes : Removed S.# column (not present in source files).
// //            Every imported contact is now also written to the
// //            "Custom Contacts" sheet (no checkboxes, plain data).
// // ============================================================

// const CONFIG = {
//   FOLDER_ID          : "1hCsF845eeV_DnSN8UU3WOQYJVCvQYmkE",
//   CONTACT_SHEET      : "Schedule Contacts",
//   CUSTOM_SHEET       : "Bulk Contacts",
//   LOG_SHEET          : "Logs",
//   PROCESSED_KEY      : "processedFileIds",
//   TRIGGER_MINUTES    : 5,

//   // ── Contact sheet layout (A–L) ───────────────────────────
//   ALL_HEADERS: [
//     "Enable",                   // A — checkbox: TRUE = send reminders (set TRUE on import)
//     "User ID",                  // B
//     "User Name",                // C
//     "Cell No",                  // D
//     "Fee",                      // E
//     "Pay Date",                 // F
//     "Package",                  // G
//     "Queue",                    // H — managed by orchestration engine (blank on import)
//     "Post Reminder Status",     // I — managed by orchestration engine (blank on import)
//     "Post Reminder Timestamp",  // J — managed by orchestration engine (blank on import)
//     "Pre Reminder Status",      // K — managed by orchestration engine (blank on import)
//     "Pre Reminder Timestamp"    // L — managed by orchestration engine (blank on import)
//   ],

//   ENABLE_COL_IDX : 0, // col A — Enable checkbox

//   // ── Custom Contacts sheet layout (A–H) ──────────────────
//   CUSTOM_HEADERS: [
//     "Enable",            // A — checkbox: TRUE = include in bulk send (set TRUE on import)
//     "User ID",           // B
//     "User Name",         // C
//     "Cell No",           // D
//     "Fee",               // E
//     "Pay Date",          // F
//     "Package",           // G
//     "Status",            // H — blank on import; updated by custom messaging engine
//     "Timestamp"          // I — blank on import; updated after each send
//   ],

//   CUSTOM_ENABLE_COL_IDX : 0, // col A — Enable checkbox in Custom Contacts

//   // Columns pulled from source files (order-independent via header matching)
//   IMPORT_COLS : ["User ID", "User Name", "Cell No", "Fee", "Pay Date", "Package"],

//   HEADER_SCAN_ROWS : 6,
//   HEADER_MIN_MATCH : 3
// };

// // ── ENTRY POINT ──────────────────────────────────────────────
// function syncContactsFromDrive() {
//   const ss     = SpreadsheetApp.getActiveSpreadsheet();
//   const contact = _getOrCreateSheet(ss, CONFIG.CONTACT_SHEET);
//   const custom  = _getOrCreateSheet(ss, CONFIG.CUSTOM_SHEET);
//   const log     = _getOrCreateSheet(ss, CONFIG.LOG_SHEET);

//   _ensureContactHeaders(contact);
//   _ensureCustomHeaders(custom);
//   _ensureLogHeaders(log);

//   // 1. Load processed file IDs
//   const props        = PropertiesService.getScriptProperties();
//   const processedRaw = props.getProperty(CONFIG.PROCESSED_KEY) || "[]";
//   let   processedIds;
//   try   { processedIds = JSON.parse(processedRaw); }
//   catch { processedIds = []; }
//   const processedSet = new Set(processedIds);

//   // 2. Collect unprocessed files from Drive folder
//   let folder;
//   try {
//     folder = DriveApp.getFolderById(CONFIG.FOLDER_ID);
//   } catch (e) {
//     _logError(log, "FOLDER", "Could not open Drive folder: " + e.message);
//     return;
//   }

//   const iter        = folder.getFiles();
//   const newFileList = [];
//   while (iter.hasNext()) {
//     const f = iter.next();
//     if (!processedSet.has(f.getId())) newFileList.push(f);
//   }

//   if (newFileList.length === 0) {
//     Logger.log("No new files found in Drive folder.");
//     return;
//   }

//   newFileList.sort((a, b) => a.getDateCreated() - b.getDateCreated());

//   // 3. Parse and merge each file
//   const newlyProcessed  = [];
//   let   grandParsed     = 0;
//   let   grandUpdated    = 0;
//   let   grandAppended   = 0;
//   let   grandDupes      = 0;
//   let   grandSkipped    = 0;

//   for (const file of newFileList) {
//     try {
//       const rows = _parseFile(file);
//       Logger.log("──────────────────────────────────────────");
//       Logger.log("File : " + file.getName());
//       Logger.log("Rows in file : " + rows.length);

//       if (rows.length > 0) {
//         const cStats = _mergeContactRows(contact, rows);  // Contact sheet — merge/upsert
//         const xStats = _mergeCustomRows(custom, rows);    // Custom Contacts — merge/upsert

//         Logger.log(
//           "Schedule Contacts result →" +
//           "  updated=" + cStats.updated + "  appended=" + cStats.appended +
//           "  dupes prevented=" + cStats.dupes + "  skipped=" + cStats.skipped
//         );
//         Logger.log(
//           "Bulk Contacts result      →" +
//           "  updated=" + xStats.updated + "  appended=" + xStats.appended +
//           "  dupes prevented=" + xStats.dupes + "  skipped=" + xStats.skipped
//         );

//         grandParsed   += rows.length;
//         grandUpdated  += xStats.updated;
//         grandAppended += xStats.appended;
//         grandDupes    += xStats.dupes;
//         grandSkipped  += xStats.skipped;
//       }

//       processedSet.add(file.getId());
//       newlyProcessed.push(file.getId());
//     } catch (e) {
//       _logError(log, file.getName(), "Error processing '" + file.getName() + "': " + e.message);
//       Logger.log("❌ Error processing " + file.getName() + ": " + e.message);
//     }
//   }

//   Logger.log("══════════════════════════════════════════");
//   Logger.log(
//     "Sync complete" +
//     " | files="             + newlyProcessed.length +
//     " | total rows parsed=" + grandParsed           +
//     " | updated="           + grandUpdated          +
//     " | appended="          + grandAppended         +
//     " | dupes prevented="   + grandDupes            +
//     " | skipped="           + grandSkipped
//   );
//   Logger.log("══════════════════════════════════════════");

//   // 4. Persist processed set
//   if (newlyProcessed.length > 0) {
//     props.setProperty(CONFIG.PROCESSED_KEY, JSON.stringify([...processedSet]));
//   }
// }

// // ── SHEET HELPERS ────────────────────────────────────────────
// function _getOrCreateSheet(ss, name) {
//   return ss.getSheetByName(name) || ss.insertSheet(name);
// }

// function _ensureContactHeaders(sheet) {
//   const range    = sheet.getRange(1, 1, 1, CONFIG.ALL_HEADERS.length);
//   const firstRow = range.getValues()[0];
//   const isEmpty  = firstRow.every(c => c === "" || c === null);

//   // Fresh empty sheet — write all headers at once
//   if (isEmpty) {
//     range.setValues([CONFIG.ALL_HEADERS]).setFontWeight("bold");
//     Logger.log("Schedule Contacts: headers written fresh (" + CONFIG.ALL_HEADERS.length + " columns).");
//     return;
//   }

//   // Existing sheet — verify each expected header and fix if stale/missing
//   CONFIG.ALL_HEADERS.forEach((name, i) => {
//     if (String(firstRow[i] || "").trim() !== name) {
//       sheet.getRange(1, i + 1).setValue(name).setFontWeight("bold");
//       Logger.log("Schedule Contacts: header col " + (i + 1) + " corrected → " + name);
//     }
//   });
//   Logger.log("Schedule Contacts: headers verified.");
// }

// function _ensureCustomHeaders(sheet) {
//   const expectedHeaders = CONFIG.CUSTOM_HEADERS; // ["Enable","User ID","User Name","Cell No","Fee","Pay Date","Package","Status","Timestamp"]
//   const lastCol         = sheet.getLastColumn();
//   const lastRow         = sheet.getLastRow();

//   // ── Case 1: completely empty sheet — write headers fresh ──
//   if (lastRow === 0 || lastCol === 0) {
//     sheet.getRange(1, 1, 1, expectedHeaders.length)
//          .setValues([expectedHeaders])
//          .setFontWeight("bold");
//     Logger.log("Bulk Contacts: headers written fresh.");
//     return;
//   }

//   const headerRow = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
//   const firstCell = String(headerRow[0] || "").trim();

//   // ── Case 2: Enable column already present — verify other headers ──
//   if (firstCell === "Enable") {
//     // Ensure all expected headers are present (non-destructive)
//     expectedHeaders.forEach((h, i) => {
//       if (String(headerRow[i] || "").trim() !== h) {
//         sheet.getRange(1, i + 1).setValue(h).setFontWeight("bold");
//       }
//     });
//     Logger.log("Bulk Contacts: headers verified (Enable column present).");
//     return;
//   }

//   // ── Case 3: Enable column MISSING — insert it at col A ──────
//   Logger.log("Bulk Contacts: Enable column missing. Inserting at col A...");
//   sheet.insertColumnBefore(1);

//   // Write "Enable" header in new col A
//   sheet.getRange(1, 1).setValue("Enable").setFontWeight("bold");

//   // Apply checkbox validation + set TRUE for all existing data rows
//   if (lastRow > 1) {
//     const dataRows  = lastRow - 1;
//     const colARange = sheet.getRange(2, 1, dataRows, 1);
//     colARange.insertCheckboxes();
//     colARange.setValue(true);
//     Logger.log("Bulk Contacts: Enable checkbox applied to " + dataRows + " existing row(s) — all set TRUE.");
//   }

//   Logger.log("Bulk Contacts: backward-compatibility fix complete.");
// }

// function _ensureLogHeaders(sheet) {
//   const h = ["Timestamp", "File / Source", "Error Details"];
//   const r = sheet.getRange(1, 1, 1, h.length).getValues()[0];
//   if (r.every(c => c === "" || c === null)) {
//     sheet.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight("bold");
//   }
// }

// // ── FILE PARSING ─────────────────────────────────────────────
// function _parseFile(file) {
//   const mime = file.getMimeType();
//   const name = file.getName().toLowerCase();
//   let rawRows;

//   if (mime === MimeType.GOOGLE_SHEETS) {
//     rawRows = SpreadsheetApp.openById(file.getId()).getSheets()[0].getDataRange().getValues();

//   } else if (mime === "text/csv" || mime === "application/csv" || name.endsWith(".csv")) {
//     rawRows = Utilities.parseCsv(file.getBlob().getDataAsString("UTF-8"));

//   } else if (mime === "text/tab-separated-values" || name.endsWith(".tsv")) {
//     rawRows = file.getBlob().getDataAsString("UTF-8")
//       .split("\n").filter(l => l.trim())
//       .map(l => l.split("\t").map(c => c.trim()));

//   } else if (
//     mime === "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" ||
//     mime === "application/vnd.ms-excel" ||
//     name.endsWith(".xlsx") || name.endsWith(".xls")
//   ) {
//     rawRows = _parseXlsx(file);

//   } else {
//     throw new Error("Unsupported file type: " + mime);
//   }

//   if (!rawRows || rawRows.length === 0) return [];

//   const headerInfo = _findHeaderRow(rawRows);
//   if (!headerInfo) throw new Error("Could not find a recognisable header row in the file.");

//   return _mapToImportCols(rawRows, headerInfo.rowIndex);
// }

// // ── XLSX via Drive REST ───────────────────────────────────────
// function _parseXlsx(file) {
//   const token    = ScriptApp.getOAuthToken();
//   const blob     = file.getBlob();
//   const boundary = "-------MARKHOR_BOUNDARY";

//   const metadata = JSON.stringify({
//     name    : file.getName() + "_temp_import",
//     mimeType: "application/vnd.google-apps.spreadsheet"
//   });

//   const bodyStart = Utilities.newBlob(
//     "--" + boundary + "\r\n" +
//     "Content-Type: application/json; charset=UTF-8\r\n\r\n" +
//     metadata + "\r\n" +
//     "--" + boundary + "\r\n" +
//     "Content-Type: " + blob.getContentType() + "\r\n\r\n"
//   ).getBytes();

//   const bodyEnd  = Utilities.newBlob("\r\n--" + boundary + "--").getBytes();
//   const fullBody = bodyStart.concat(blob.getBytes()).concat(bodyEnd);

//   const response = UrlFetchApp.fetch(
//     "https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart",
//     {
//       method            : "POST",
//       contentType       : "multipart/related; boundary=" + boundary,
//       headers           : { Authorization: "Bearer " + token },
//       payload           : Utilities.newBlob(fullBody).getBytes(),
//       muteHttpExceptions: true
//     }
//   );

//   const result = JSON.parse(response.getContentText());
//   if (!result.id) throw new Error("XLSX upload failed: " + response.getContentText());

//   let data;
//   try {
//     data = SpreadsheetApp.openById(result.id).getSheets()[0].getDataRange().getValues();
//   } finally {
//     try { DriveApp.getFileById(result.id).setTrashed(true); } catch (_) {}
//   }
//   return data;
// }

// // ── FLEXIBLE HEADER DETECTION ────────────────────────────────
// function _findHeaderRow(rawRows) {
//   const normMap = {};
//   CONFIG.IMPORT_COLS.forEach(c => { normMap[c.toLowerCase().trim()] = c; });

//   const scanRows = Math.min(CONFIG.HEADER_SCAN_ROWS, rawRows.length);
//   for (let r = 0; r < scanRows; r++) {
//     const matchCount = rawRows[r].filter(
//       cell => normMap[String(cell).toLowerCase().trim()] !== undefined
//     ).length;
//     if (matchCount >= CONFIG.HEADER_MIN_MATCH) return { rowIndex: r };
//   }
//   return null;
// }

// // ── ROW MAPPING ──────────────────────────────────────────────
// function _mapToImportCols(rawRows, headerRowIndex) {
//   const normMap = {};
//   CONFIG.IMPORT_COLS.forEach(c => { normMap[c.toLowerCase().trim()] = c; });

//   const fileColToCanonical = {};
//   rawRows[headerRowIndex].forEach((cell, i) => {
//     const canonical = normMap[String(cell).toLowerCase().trim()];
//     if (canonical) fileColToCanonical[i] = canonical;
//   });

//   const result = [];
//   for (let r = headerRowIndex + 1; r < rawRows.length; r++) {
//     const row = rawRows[r];
//     if (row.every(c => c === "" || c === null || c === undefined)) continue;
//     const obj = {};
//     CONFIG.IMPORT_COLS.forEach(col => { obj[col] = ""; });
//     Object.entries(fileColToCanonical).forEach(([colIdx, canonical]) => {
//       obj[canonical] = row[colIdx] ?? "";
//     });
//     result.push(obj);
//   }
//   return result;
// }

// // ── MERGE INTO CONTACT SHEET (upsert by User ID only) ────────
// /**
//  * Match rule: User ID is the ONLY key used to find existing rows.
//  *   • User ID matches           → UPDATE (Cell No updated if changed)
//  *   • User ID not found         → APPEND (even if Cell No already exists)
//  *   • Duplicates within file    → counted and skipped
//  *
//  * @returns {{ updated, appended, dupes, skipped }}
//  */
// function _mergeContactRows(sheet, importRows) {
//   const empty = { updated: 0, appended: 0, dupes: 0, skipped: 0 };
//   if (importRows.length === 0) return empty;

//   // ── Resolve live column positions from header row ─────────
//   const totalCols  = Math.max(sheet.getLastColumn(), CONFIG.ALL_HEADERS.length);
//   const headerVals = sheet.getRange(1, 1, 1, totalCols).getValues()[0];

//   const col = name => {
//     let i = headerVals.findIndex(h => String(h).trim() === name);
//     if (i === -1) i = headerVals.findIndex(
//       h => String(h).toLowerCase().trim() === name.toLowerCase().trim()
//     );
//     return i;
//   };

//   const IDX = {
//     enable      : col("Enable"),        // A (0) — set TRUE on new rows, preserved on update
//     userId      : col("User ID"),       // B (1) — updated on sync
//     userName    : col("User Name"),     // C (2) — updated on sync
//     cellNo      : col("Cell No"),       // D (3) — updated on sync
//     fee         : col("Fee"),           // E (4) — updated on sync
//     payDate     : col("Pay Date"),      // F (5) — updated on sync
//     pkg         : col("Package")        // G (6) — updated on sync
//     // H  Queue                   — preserved on update, blank on new rows (managed by engine)
//     // I  Post Reminder Status    — preserved on update, blank on new rows (managed by engine)
//     // J  Post Reminder Timestamp — preserved on update, blank on new rows (managed by engine)
//     // K  Pre Reminder Status     — preserved on update, blank on new rows (managed by engine)
//     // L  Pre Reminder Timestamp  — preserved on update, blank on new rows (managed by engine)
//   };

//   // ── Load all existing data in one read ────────────────────
//   const lastRow      = sheet.getLastRow();
//   const existingData = lastRow > 1
//     ? sheet.getRange(2, 1, lastRow - 1, totalCols).getValues()
//     : [];

//   // ── Build lookup Map: User ID only ──────────────────────────
//   // Cell No is NOT used for matching — same number + different ID = new contact
//   const byUserId = new Map();

//   for (let i = 0; i < existingData.length; i++) {
//     const r   = existingData[i];
//     const uid = _normKey(IDX.userId >= 0 ? String(r[IDX.userId] || "") : "");
//     if (uid) byUserId.set(uid, i);
//   }

//   // ── Process each incoming row ─────────────────────────────
//   const handledIdx  = new Set();
//   const handledKeys = new Set();

//   let updated = 0, appended = 0, dupes = 0, skipped = 0;
//   const toAppend = [];

//   for (const rowObj of importRows) {
//     const cellNo = String(rowObj["Cell No"] || "").trim();
//     const userId = String(rowObj["User ID"] || "").trim();
//     const nCell  = _normKey(cellNo);
//     const nId    = _normKey(userId);

//     if (!nId) {
//       Logger.log("Schedule Contacts merge: skipped — User ID is blank (required for matching).");
//       skipped++;
//       continue;
//     }

//     // Duplicate within this import run — checked by User ID only
//     if (handledKeys.has(nId)) {
//       Logger.log("Schedule Contacts merge: duplicate User ID in file — UserID=" + userId + " (skipped).");
//       dupes++;
//       continue;
//     }

//     // Find match by User ID only
//     let existIdx = -1;
//     if (nId && byUserId.has(nId)) existIdx = byUserId.get(nId);

//     if (existIdx !== -1) {
//       // ── UPDATE existing row ──────────────────────────────
//       if (handledIdx.has(existIdx)) {
//         Logger.log("Schedule Contacts merge: duplicate maps to same existing row — CellNo=" + cellNo + " / UserID=" + userId + " (skipped).");
//         dupes++;
//         continue;
//       }

//       const row = existingData[existIdx];

//       // Update data fields only
//       if (IDX.userName >= 0) row[IDX.userName] = rowObj["User Name"];
//       if (IDX.fee      >= 0) row[IDX.fee]      = rowObj["Fee"];
//       if (IDX.payDate  >= 0) row[IDX.payDate]  = rowObj["Pay Date"];
//       if (IDX.pkg      >= 0) row[IDX.pkg]      = rowObj["Package"];
//       if (IDX.cellNo   >= 0 && cellNo) row[IDX.cellNo] = cellNo;
//       if (IDX.userId   >= 0 && userId) row[IDX.userId] = userId;
//       // Enable, Queue, Post/Pre Reminder Status/Timestamp → NOT touched on update

//       sheet.getRange(existIdx + 2, 1, 1, totalCols).setValues([row]);

//       byUserId.set(nId, existIdx); // refresh map with updated ID
//       handledIdx.add(existIdx);
//       handledKeys.add(nId);

//       updated++;

//     } else {
//       // ── APPEND new row ───────────────────────────────────
//       const newRow = new Array(totalCols).fill("");
//       if (IDX.enable   >= 0) newRow[IDX.enable]   = true;
//       if (IDX.userId   >= 0) newRow[IDX.userId]   = userId;
//       if (IDX.userName >= 0) newRow[IDX.userName] = rowObj["User Name"] ?? "";
//       if (IDX.cellNo   >= 0) newRow[IDX.cellNo]   = cellNo;
//       if (IDX.fee      >= 0) newRow[IDX.fee]      = rowObj["Fee"]      ?? "";
//       if (IDX.payDate  >= 0) newRow[IDX.payDate]  = rowObj["Pay Date"] ?? "";
//       if (IDX.pkg      >= 0) newRow[IDX.pkg]      = rowObj["Package"]  ?? "";
//       // Queue, Post/Pre Reminder Status/Timestamp — left blank (managed by orchestration engine)

//       toAppend.push(newRow);

//       const virtualIdx = existingData.length + toAppend.length;
//       byUserId.set(nId, virtualIdx); // prevent same-file duplicate from being appended twice
//       handledKeys.add(nId);

//       appended++;
//     }
//   }

//   // ── Batch-write all new rows ──────────────────────────────
//   if (toAppend.length > 0) {
//     const startRow = sheet.getLastRow() + 1;
//     sheet.getRange(startRow, 1, toAppend.length, totalCols).setValues(toAppend);

//     if (IDX.enable >= 0) {
//       sheet.getRange(startRow, IDX.enable + 1, toAppend.length, 1)
//            .insertCheckboxes()
//            .setValue(true);
//     }
//   }

//   return { updated, appended, dupes, skipped };
// }

// // ── MERGE INTO CUSTOM CONTACTS SHEET (upsert by User ID only) ──
// /**
//  * Match rule: User ID is the ONLY key used to find existing rows.
//  *   • User ID matches        → UPDATE (Cell No updated if changed)
//  *   • User ID not found      → APPEND (even if Cell No already exists)
//  *   • Duplicates within file → counted and skipped
//  *
//  * @returns {{ updated, appended, dupes, skipped }}
//  */
// function _mergeCustomRows(sheet, importRows) {
//   const empty = { updated: 0, appended: 0, dupes: 0, skipped: 0 };
//   if (importRows.length === 0) return empty;

//   // ── Resolve live column positions ─────────────────────────
//   const totalCols  = Math.max(sheet.getLastColumn(), CONFIG.CUSTOM_HEADERS.length);
//   const headerVals = sheet.getRange(1, 1, 1, totalCols).getValues()[0];

//   const col = name => {
//     let i = headerVals.findIndex(h => String(h).trim() === name);
//     if (i === -1) i = headerVals.findIndex(
//       h => String(h).toLowerCase().trim() === name.toLowerCase().trim()
//     );
//     return i;
//   };

//   const IDX = {
//     enable   : col("Enable"),     // A — preserved on update
//     userId   : col("User ID"),    // B
//     userName : col("User Name"),  // C — updated
//     cellNo   : col("Cell No"),    // D — updated
//     fee      : col("Fee"),        // E — updated
//     payDate  : col("Pay Date"),   // F — updated
//     pkg      : col("Package"),    // G — updated
//     status   : col("Status"),     // H — preserved on update
//     timestamp: col("Timestamp")   // I — preserved on update
//   };

//   // Warn if any column couldn't be resolved
//   Object.entries(IDX).forEach(([name, idx]) => {
//     if (idx === -1) Logger.log("⚠️ Merge: column not found in header — " + name);
//   });

//   // ── Load all existing data into memory in one read ─────────
//   const lastRow      = sheet.getLastRow();
//   const existingData = lastRow > 1
//     ? sheet.getRange(2, 1, lastRow - 1, totalCols).getValues()
//     : [];

//   // ── Build lookup Map: User ID only ──────────────────────────
//   // Cell No is NOT used for matching — same number + different ID = new contact
//   const byUserId = new Map(); // normalised user id → index

//   for (let i = 0; i < existingData.length; i++) {
//     const r   = existingData[i];
//     const uid = _normKey(IDX.userId >= 0 ? String(r[IDX.userId] || "") : "");
//     if (uid) byUserId.set(uid, i);
//   }

//   // ── Process each incoming row ──────────────────────────────
//   // handledIdx   : existingData indexes already touched this run (detect same-row dupes)
//   // handledKeys  : normalised keys already handled this run (detect new-row dupes)
//   const handledIdx  = new Set();
//   const handledKeys = new Set();

//   let updated = 0, appended = 0, dupes = 0, skipped = 0;
//   const toAppend = []; // new rows collected for batch write

//   for (const rowObj of importRows) {
//     const cellNo = String(rowObj["Cell No"] || "").trim();
//     const userId = String(rowObj["User ID"] || "").trim();
//     const nCell  = _normKey(cellNo);
//     const nId    = _normKey(userId);

//     // Require User ID (the sole match key)
//     if (!nId) {
//       Logger.log("Merge: skipped — User ID is blank (required for matching).");
//       skipped++;
//       continue;
//     }

//     // Detect duplicates within this import run — by User ID only
//     if (handledKeys.has(nId)) {
//       Logger.log("Merge: duplicate User ID in file — UserID=" + userId + " (skipped).");
//       dupes++;
//       continue;
//     }

//     // Find matching existing row by User ID only
//     let existIdx = -1;
//     if (nId && byUserId.has(nId)) existIdx = byUserId.get(nId);

//     if (existIdx !== -1) {
//       // ── UPDATE existing row ──────────────────────────────
//       if (handledIdx.has(existIdx)) {
//         // Two incoming rows matched the same existing row — second is a dupe
//         Logger.log("Merge: duplicate maps to same existing row — CellNo=" + cellNo + " / UserID=" + userId + " (skipped).");
//         dupes++;
//         continue;
//       }

//       const row = existingData[existIdx];

//       // Overwrite data fields (Fee=0 is valid and will be written)
//       if (IDX.userName >= 0) row[IDX.userName] = rowObj["User Name"];
//       if (IDX.fee      >= 0) row[IDX.fee]      = rowObj["Fee"];
//       if (IDX.payDate  >= 0) row[IDX.payDate]  = rowObj["Pay Date"];
//       if (IDX.pkg      >= 0) row[IDX.pkg]      = rowObj["Package"];
//       // Only update keys if new value is non-blank (don't wipe existing key with empty)
//       if (IDX.cellNo >= 0 && cellNo) row[IDX.cellNo] = cellNo;
//       if (IDX.userId >= 0 && userId) row[IDX.userId] = userId;
//       // Enable, Status, Timestamp → NOT touched (preserved as-is)

//       // Write updated row back to sheet immediately (single-row write)
//       sheet.getRange(existIdx + 2, 1, 1, totalCols).setValues([row]);

//       byUserId.set(nId, existIdx); // refresh map with updated ID
//       handledIdx.add(existIdx);
//       handledKeys.add(nId);

//       updated++;

//     } else {
//       // ── APPEND new row ───────────────────────────────────
//       const newRow = new Array(totalCols).fill("");
//       if (IDX.enable   >= 0) newRow[IDX.enable]   = true; // Enable = TRUE for new contacts
//       if (IDX.userId   >= 0) newRow[IDX.userId]   = userId;
//       if (IDX.userName >= 0) newRow[IDX.userName] = rowObj["User Name"] ?? "";
//       if (IDX.cellNo   >= 0) newRow[IDX.cellNo]   = cellNo;
//       if (IDX.fee      >= 0) newRow[IDX.fee]      = rowObj["Fee"]       ?? "";
//       if (IDX.payDate  >= 0) newRow[IDX.payDate]  = rowObj["Pay Date"]  ?? "";
//       if (IDX.pkg      >= 0) newRow[IDX.pkg]      = rowObj["Package"]   ?? "";
//       // Status and Timestamp remain "" (blank — managed by messaging engine)

//       toAppend.push(newRow);

//       const virtualIdx = existingData.length + toAppend.length; // unique per new row
//       byUserId.set(nId, virtualIdx); // prevent same-file duplicate from being appended twice
//       handledKeys.add(nId);

//       appended++;
//     }
//   }

//   // ── Batch-write all new rows at once ──────────────────────
//   if (toAppend.length > 0) {
//     const startRow = sheet.getLastRow() + 1;
//     sheet.getRange(startRow, 1, toAppend.length, totalCols).setValues(toAppend);

//     // Apply checkbox validation to Enable column for new rows
//     if (IDX.enable >= 0) {
//       sheet.getRange(startRow, IDX.enable + 1, toAppend.length, 1)
//            .insertCheckboxes()
//            .setValue(true);
//     }
//   }

//   return { updated, appended, dupes, skipped };
// }

// // ── KEY NORMALISER ───────────────────────────────────────────
// /**
//  * Strips whitespace, dashes, parentheses, dots and plus signs then
//  * lowercases — used to compare Cell No and User ID values consistently.
//  */
// function _normKey(val) {
//   return String(val || "").trim().toLowerCase().replace(/[\s\-\(\)\+\.]/g, "");
// }

// // ── ERROR LOGGING ────────────────────────────────────────────
// function _logError(logSheet, source, message) {
//   logSheet.appendRow([new Date(), source, message]);
// }

// // ── TRIGGER MANAGEMENT ───────────────────────────────────────
// function createSyncTrigger() {
//   const fn = "syncContactsFromDrive";
//   ScriptApp.getProjectTriggers().forEach(t => {
//     if (t.getHandlerFunction() === fn) ScriptApp.deleteTrigger(t);
//   });
//   ScriptApp.newTrigger(fn).timeBased().everyMinutes(CONFIG.TRIGGER_MINUTES).create();
//   Logger.log("Sync trigger set: every " + CONFIG.TRIGGER_MINUTES + " min.");
// }

// function removeSyncTrigger() {
//   ScriptApp.getProjectTriggers().forEach(t => {
//     if (t.getHandlerFunction() === "syncContactsFromDrive") ScriptApp.deleteTrigger(t);
//   });
//   Logger.log("Sync trigger removed.");
// }

// function resetProcessedFiles() {
//   PropertiesService.getScriptProperties().deleteProperty(CONFIG.PROCESSED_KEY);
//   Logger.log("Processed list cleared — all files will re-import on next run.");
// }

// ============================================================
//  MARKHOR — Contact Sync from Google Drive
//  Version : 1.5.0
//  Changes : Removed S.# column (not present in source files).
//            Every imported contact is now also written to the
//            "Custom Contacts" sheet (no checkboxes, plain data).
// ============================================================

const CONFIG = {
  FOLDER_ID          : "1hCsF845eeV_DnSN8UU3WOQYJVCvQYmkE",
  CONTACT_SHEET      : "Schedule Contacts",
  CUSTOM_SHEET       : "Bulk Contacts",
  LOG_SHEET          : "Logs",
  PROCESSED_KEY      : "processedFileIds",
  TRIGGER_MINUTES    : 5,

  // ── Contact sheet layout (A–L) ───────────────────────────
  ALL_HEADERS: [
    "Enable",                   // A — checkbox: TRUE = send reminders (set TRUE on import)
    "User ID",                  // B
    "User Name",                // C
    "Cell No",                  // D
    "Fee",                      // E
    "Pay Date",                 // F
    "Package",                  // G
    "Queue",                    // H — managed by orchestration engine (blank on import)
    "Pre Reminder Status",      // I — managed by orchestration engine (blank on import)
    "Pre Reminder Timestamp",   // J — managed by orchestration engine (blank on import)
    "Post Reminder Status",     // K — managed by orchestration engine (blank on import)
    "Post Reminder Timestamp"   // L — managed by orchestration engine (blank on import)
  ],

  ENABLE_COL_IDX : 0, // col A — Enable checkbox

  // ── Custom Contacts sheet layout (A–H) ──────────────────
  CUSTOM_HEADERS: [
    "Enable",            // A — checkbox: TRUE = include in bulk send (set TRUE on import)
    "User ID",           // B
    "User Name",         // C
    "Cell No",           // D
    "Fee",               // E
    "Pay Date",          // F
    "Package",           // G
    "Queue",             // H — managed by bulk messaging engine (blank on import)
    "Status",            // I — blank on import; updated by custom messaging engine
    "Timestamp"          // J — blank on import; updated after each send
  ],

  CUSTOM_ENABLE_COL_IDX : 0, // col A — Enable checkbox in Custom Contacts

  // Columns pulled from source files (order-independent via header matching)
  IMPORT_COLS : ["User ID", "User Name", "Cell No", "Fee", "Pay Date", "Package"],

  HEADER_SCAN_ROWS : 6,
  HEADER_MIN_MATCH : 3
};

// ── ENTRY POINT ──────────────────────────────────────────────
function syncContactsFromDrive() {
  const ss     = SpreadsheetApp.getActiveSpreadsheet();
  const contact = _getOrCreateSheet(ss, CONFIG.CONTACT_SHEET);
  const custom  = _getOrCreateSheet(ss, CONFIG.CUSTOM_SHEET);
  const log     = _getOrCreateSheet(ss, CONFIG.LOG_SHEET);

  _ensureContactHeaders(contact);
  _ensureCustomHeaders(custom);
  _ensureLogHeaders(log);

  // 1. Load processed file IDs
  const props        = PropertiesService.getScriptProperties();
  const processedRaw = props.getProperty(CONFIG.PROCESSED_KEY) || "[]";
  let   processedIds;
  try   { processedIds = JSON.parse(processedRaw); }
  catch { processedIds = []; }
  const processedSet = new Set(processedIds);

  // 2. Collect unprocessed files from Drive folder
  let folder;
  try {
    folder = DriveApp.getFolderById(CONFIG.FOLDER_ID);
  } catch (e) {
    _logError(log, "FOLDER", "Could not open Drive folder: " + e.message);
    return;
  }

  const iter        = folder.getFiles();
  const newFileList = [];
  while (iter.hasNext()) {
    const f = iter.next();
    if (!processedSet.has(f.getId())) newFileList.push(f);
  }

  if (newFileList.length === 0) {
    Logger.log("No new files found in Drive folder.");
    return;
  }

  newFileList.sort((a, b) => a.getDateCreated() - b.getDateCreated());

  // 3. Parse and merge each file
  const newlyProcessed  = [];
  let   grandParsed     = 0;
  let   grandUpdated    = 0;
  let   grandAppended   = 0;
  let   grandDupes      = 0;
  let   grandSkipped    = 0;

  for (const file of newFileList) {
    try {
      const rows = _parseFile(file);
      Logger.log("──────────────────────────────────────────");
      Logger.log("File : " + file.getName());
      Logger.log("Rows in file : " + rows.length);

      if (rows.length > 0) {
        const cStats = _mergeContactRows(contact, rows);  // Contact sheet — merge/upsert
        const xStats = _mergeCustomRows(custom, rows);    // Custom Contacts — merge/upsert

        Logger.log(
          "Schedule Contacts result →" +
          "  updated=" + cStats.updated + "  appended=" + cStats.appended +
          "  dupes prevented=" + cStats.dupes + "  skipped=" + cStats.skipped
        );
        Logger.log(
          "Bulk Contacts result      →" +
          "  updated=" + xStats.updated + "  appended=" + xStats.appended +
          "  dupes prevented=" + xStats.dupes + "  skipped=" + xStats.skipped
        );

        grandParsed   += rows.length;
        grandUpdated  += xStats.updated;
        grandAppended += xStats.appended;
        grandDupes    += xStats.dupes;
        grandSkipped  += xStats.skipped;
      }

      processedSet.add(file.getId());
      newlyProcessed.push(file.getId());
    } catch (e) {
      _logError(log, file.getName(), "Error processing '" + file.getName() + "': " + e.message);
      Logger.log("❌ Error processing " + file.getName() + ": " + e.message);
    }
  }

  Logger.log("══════════════════════════════════════════");
  Logger.log(
    "Sync complete" +
    " | files="             + newlyProcessed.length +
    " | total rows parsed=" + grandParsed           +
    " | updated="           + grandUpdated          +
    " | appended="          + grandAppended         +
    " | dupes prevented="   + grandDupes            +
    " | skipped="           + grandSkipped
  );
  Logger.log("══════════════════════════════════════════");

  // 4. Persist processed set
  if (newlyProcessed.length > 0) {
    props.setProperty(CONFIG.PROCESSED_KEY, JSON.stringify([...processedSet]));
  }
}

// ── SHEET HELPERS ────────────────────────────────────────────
function _getOrCreateSheet(ss, name) {
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function _ensureContactHeaders(sheet) {
  const range    = sheet.getRange(1, 1, 1, CONFIG.ALL_HEADERS.length);
  const firstRow = range.getValues()[0];
  const isEmpty  = firstRow.every(c => c === "" || c === null);

  // Fresh empty sheet — write all headers at once
  if (isEmpty) {
    range.setValues([CONFIG.ALL_HEADERS]).setFontWeight("bold");
    Logger.log("Schedule Contacts: headers written fresh (" + CONFIG.ALL_HEADERS.length + " columns).");
    return;
  }

  // Existing sheet — verify each expected header and fix if stale/missing
  CONFIG.ALL_HEADERS.forEach((name, i) => {
    if (String(firstRow[i] || "").trim() !== name) {
      sheet.getRange(1, i + 1).setValue(name).setFontWeight("bold");
      Logger.log("Schedule Contacts: header col " + (i + 1) + " corrected → " + name);
    }
  });
  Logger.log("Schedule Contacts: headers verified.");
}

function _ensureCustomHeaders(sheet) {
  const expectedHeaders = CONFIG.CUSTOM_HEADERS; // ["Enable","User ID","User Name","Cell No","Fee","Pay Date","Package","Status","Timestamp"]
  const lastCol         = sheet.getLastColumn();
  const lastRow         = sheet.getLastRow();

  // ── Case 1: completely empty sheet — write headers fresh ──
  if (lastRow === 0 || lastCol === 0) {
    sheet.getRange(1, 1, 1, expectedHeaders.length)
         .setValues([expectedHeaders])
         .setFontWeight("bold");
    Logger.log("Bulk Contacts: headers written fresh.");
    return;
  }

  const headerRow = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const firstCell = String(headerRow[0] || "").trim();

  // ── Case 2: Enable column already present — verify other headers ──
  if (firstCell === "Enable") {
    // Ensure all expected headers are present (non-destructive)
    expectedHeaders.forEach((h, i) => {
      if (String(headerRow[i] || "").trim() !== h) {
        sheet.getRange(1, i + 1).setValue(h).setFontWeight("bold");
      }
    });
    Logger.log("Bulk Contacts: headers verified (Enable column present).");
    return;
  }

  // ── Case 3: Enable column MISSING — insert it at col A ──────
  Logger.log("Bulk Contacts: Enable column missing. Inserting at col A...");
  sheet.insertColumnBefore(1);

  // Write "Enable" header in new col A
  sheet.getRange(1, 1).setValue("Enable").setFontWeight("bold");

  // Apply checkbox validation + set TRUE for all existing data rows
  if (lastRow > 1) {
    const dataRows  = lastRow - 1;
    const colARange = sheet.getRange(2, 1, dataRows, 1);
    colARange.insertCheckboxes();
    colARange.setValue(true);
    Logger.log("Bulk Contacts: Enable checkbox applied to " + dataRows + " existing row(s) — all set TRUE.");
  }

  Logger.log("Bulk Contacts: backward-compatibility fix complete.");
}

function _ensureLogHeaders(sheet) {
  const h = ["Timestamp", "File / Source", "Error Details"];
  const r = sheet.getRange(1, 1, 1, h.length).getValues()[0];
  if (r.every(c => c === "" || c === null)) {
    sheet.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight("bold");
  }
}

// ── FILE PARSING ─────────────────────────────────────────────
function _parseFile(file) {
  const mime = file.getMimeType();
  const name = file.getName().toLowerCase();
  let rawRows;

  if (mime === MimeType.GOOGLE_SHEETS) {
    rawRows = SpreadsheetApp.openById(file.getId()).getSheets()[0].getDataRange().getValues();

  } else if (mime === "text/csv" || mime === "application/csv" || name.endsWith(".csv")) {
    rawRows = Utilities.parseCsv(file.getBlob().getDataAsString("UTF-8"));

  } else if (mime === "text/tab-separated-values" || name.endsWith(".tsv")) {
    rawRows = file.getBlob().getDataAsString("UTF-8")
      .split("\n").filter(l => l.trim())
      .map(l => l.split("\t").map(c => c.trim()));

  } else if (
    mime === "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" ||
    mime === "application/vnd.ms-excel" ||
    name.endsWith(".xlsx") || name.endsWith(".xls")
  ) {
    rawRows = _parseXlsx(file);

  } else {
    throw new Error("Unsupported file type: " + mime);
  }

  if (!rawRows || rawRows.length === 0) return [];

  const headerInfo = _findHeaderRow(rawRows);
  if (!headerInfo) throw new Error("Could not find a recognisable header row in the file.");

  return _mapToImportCols(rawRows, headerInfo.rowIndex);
}

// ── XLSX via Drive REST ───────────────────────────────────────
function _parseXlsx(file) {
  const token    = ScriptApp.getOAuthToken();
  const blob     = file.getBlob();
  const boundary = "-------MARKHOR_BOUNDARY";

  const metadata = JSON.stringify({
    name    : file.getName() + "_temp_import",
    mimeType: "application/vnd.google-apps.spreadsheet"
  });

  const bodyStart = Utilities.newBlob(
    "--" + boundary + "\r\n" +
    "Content-Type: application/json; charset=UTF-8\r\n\r\n" +
    metadata + "\r\n" +
    "--" + boundary + "\r\n" +
    "Content-Type: " + blob.getContentType() + "\r\n\r\n"
  ).getBytes();

  const bodyEnd  = Utilities.newBlob("\r\n--" + boundary + "--").getBytes();
  const fullBody = bodyStart.concat(blob.getBytes()).concat(bodyEnd);

  const response = UrlFetchApp.fetch(
    "https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart",
    {
      method            : "POST",
      contentType       : "multipart/related; boundary=" + boundary,
      headers           : { Authorization: "Bearer " + token },
      payload           : Utilities.newBlob(fullBody).getBytes(),
      muteHttpExceptions: true
    }
  );

  const result = JSON.parse(response.getContentText());
  if (!result.id) throw new Error("XLSX upload failed: " + response.getContentText());

  let data;
  try {
    data = SpreadsheetApp.openById(result.id).getSheets()[0].getDataRange().getValues();
  } finally {
    try { DriveApp.getFileById(result.id).setTrashed(true); } catch (_) {}
  }
  return data;
}

// ── FLEXIBLE HEADER DETECTION ────────────────────────────────
function _findHeaderRow(rawRows) {
  const normMap = {};
  CONFIG.IMPORT_COLS.forEach(c => { normMap[c.toLowerCase().trim()] = c; });

  const scanRows = Math.min(CONFIG.HEADER_SCAN_ROWS, rawRows.length);
  for (let r = 0; r < scanRows; r++) {
    const matchCount = rawRows[r].filter(
      cell => normMap[String(cell).toLowerCase().trim()] !== undefined
    ).length;
    if (matchCount >= CONFIG.HEADER_MIN_MATCH) return { rowIndex: r };
  }
  return null;
}

// ── ROW MAPPING ──────────────────────────────────────────────
function _mapToImportCols(rawRows, headerRowIndex) {
  const normMap = {};
  CONFIG.IMPORT_COLS.forEach(c => { normMap[c.toLowerCase().trim()] = c; });

  const fileColToCanonical = {};
  rawRows[headerRowIndex].forEach((cell, i) => {
    const canonical = normMap[String(cell).toLowerCase().trim()];
    if (canonical) fileColToCanonical[i] = canonical;
  });

  const result = [];
  for (let r = headerRowIndex + 1; r < rawRows.length; r++) {
    const row = rawRows[r];
    if (row.every(c => c === "" || c === null || c === undefined)) continue;
    const obj = {};
    CONFIG.IMPORT_COLS.forEach(col => { obj[col] = ""; });
    Object.entries(fileColToCanonical).forEach(([colIdx, canonical]) => {
      obj[canonical] = row[colIdx] ?? "";
    });
    result.push(obj);
  }
  return result;
}

// ── MERGE INTO CONTACT SHEET (upsert by User ID only) ────────
/**
 * Match rule: User ID is the ONLY key used to find existing rows.
 *   • User ID matches           → UPDATE (Cell No updated if changed)
 *   • User ID not found         → APPEND (even if Cell No already exists)
 *   • Duplicates within file    → counted and skipped
 *
 * @returns {{ updated, appended, dupes, skipped }}
 */
function _mergeContactRows(sheet, importRows) {
  const empty = { updated: 0, appended: 0, dupes: 0, skipped: 0 };
  if (importRows.length === 0) return empty;

  // ── Resolve live column positions from header row ─────────
  const totalCols  = Math.max(sheet.getLastColumn(), CONFIG.ALL_HEADERS.length);
  const headerVals = sheet.getRange(1, 1, 1, totalCols).getValues()[0];

  const col = name => {
    let i = headerVals.findIndex(h => String(h).trim() === name);
    if (i === -1) i = headerVals.findIndex(
      h => String(h).toLowerCase().trim() === name.toLowerCase().trim()
    );
    return i;
  };

  const IDX = {
    enable      : col("Enable"),        // A (0) — set TRUE on new rows, preserved on update
    userId      : col("User ID"),       // B (1) — updated on sync
    userName    : col("User Name"),     // C (2) — updated on sync
    cellNo      : col("Cell No"),       // D (3) — updated on sync
    fee         : col("Fee"),           // E (4) — updated on sync
    payDate     : col("Pay Date"),      // F (5) — updated on sync
    pkg         : col("Package")        // G (6) — updated on sync
    // H  Queue                   — preserved on update, blank on new rows (managed by engine)
    // I  Post Reminder Status    — preserved on update, blank on new rows (managed by engine)
    // J  Post Reminder Timestamp — preserved on update, blank on new rows (managed by engine)
    // K  Pre Reminder Status     — preserved on update, blank on new rows (managed by engine)
    // L  Pre Reminder Timestamp  — preserved on update, blank on new rows (managed by engine)
  };

  // ── Load all existing data in one read ────────────────────
  const lastRow      = sheet.getLastRow();
  const existingData = lastRow > 1
    ? sheet.getRange(2, 1, lastRow - 1, totalCols).getValues()
    : [];

  // ── Build lookup Map: User ID only ──────────────────────────
  // Cell No is NOT used for matching — same number + different ID = new contact
  const byUserId = new Map();

  for (let i = 0; i < existingData.length; i++) {
    const r   = existingData[i];
    const uid = _normKey(IDX.userId >= 0 ? String(r[IDX.userId] || "") : "");
    if (uid) byUserId.set(uid, i);
  }

  // ── Process each incoming row ─────────────────────────────
  const handledIdx  = new Set();
  const handledKeys = new Set();

  let updated = 0, appended = 0, dupes = 0, skipped = 0;
  const toAppend = [];

  for (const rowObj of importRows) {
    const cellNo = String(rowObj["Cell No"] || "").trim();
    const userId = String(rowObj["User ID"] || "").trim();
    const nCell  = _normKey(cellNo);
    const nId    = _normKey(userId);

    if (!nId) {
      Logger.log("Schedule Contacts merge: skipped — User ID is blank (required for matching).");
      skipped++;
      continue;
    }

    // Duplicate within this import run — checked by User ID only
    if (handledKeys.has(nId)) {
      Logger.log("Schedule Contacts merge: duplicate User ID in file — UserID=" + userId + " (skipped).");
      dupes++;
      continue;
    }

    // Find match by User ID only
    let existIdx = -1;
    if (nId && byUserId.has(nId)) existIdx = byUserId.get(nId);

    if (existIdx !== -1) {
      // ── UPDATE existing row ──────────────────────────────
      if (handledIdx.has(existIdx)) {
        Logger.log("Schedule Contacts merge: duplicate maps to same existing row — CellNo=" + cellNo + " / UserID=" + userId + " (skipped).");
        dupes++;
        continue;
      }

      const row = existingData[existIdx];

      // Update data fields only
      if (IDX.userName >= 0) row[IDX.userName] = rowObj["User Name"];
      if (IDX.fee      >= 0) row[IDX.fee]      = rowObj["Fee"];
      if (IDX.payDate  >= 0) row[IDX.payDate]  = rowObj["Pay Date"];
      if (IDX.pkg      >= 0) row[IDX.pkg]      = rowObj["Package"];
      if (IDX.cellNo   >= 0 && cellNo) row[IDX.cellNo] = cellNo;
      if (IDX.userId   >= 0 && userId) row[IDX.userId] = userId;
      // Enable, Queue, Post/Pre Reminder Status/Timestamp → NOT touched on update

      sheet.getRange(existIdx + 2, 1, 1, totalCols).setValues([row]);

      byUserId.set(nId, existIdx); // refresh map with updated ID
      handledIdx.add(existIdx);
      handledKeys.add(nId);

      updated++;

    } else {
      // ── APPEND new row ───────────────────────────────────
      const newRow = new Array(totalCols).fill("");
      if (IDX.enable   >= 0) newRow[IDX.enable]   = true;
      if (IDX.userId   >= 0) newRow[IDX.userId]   = userId;
      if (IDX.userName >= 0) newRow[IDX.userName] = rowObj["User Name"] ?? "";
      if (IDX.cellNo   >= 0) newRow[IDX.cellNo]   = cellNo;
      if (IDX.fee      >= 0) newRow[IDX.fee]      = rowObj["Fee"]      ?? "";
      if (IDX.payDate  >= 0) newRow[IDX.payDate]  = rowObj["Pay Date"] ?? "";
      if (IDX.pkg      >= 0) newRow[IDX.pkg]      = rowObj["Package"]  ?? "";
      // Queue, Post/Pre Reminder Status/Timestamp — left blank (managed by orchestration engine)

      toAppend.push(newRow);

      const virtualIdx = existingData.length + toAppend.length;
      byUserId.set(nId, virtualIdx); // prevent same-file duplicate from being appended twice
      handledKeys.add(nId);

      appended++;
    }
  }

  // ── Batch-write all new rows ──────────────────────────────
  if (toAppend.length > 0) {
    const startRow = sheet.getLastRow() + 1;
    sheet.getRange(startRow, 1, toAppend.length, totalCols).setValues(toAppend);

    if (IDX.enable >= 0) {
      sheet.getRange(startRow, IDX.enable + 1, toAppend.length, 1)
           .insertCheckboxes()
           .setValue(true);
    }
  }

  return { updated, appended, dupes, skipped };
}

// ── MERGE INTO CUSTOM CONTACTS SHEET (upsert by User ID only) ──
/**
 * Match rule: User ID is the ONLY key used to find existing rows.
 *   • User ID matches        → UPDATE (Cell No updated if changed)
 *   • User ID not found      → APPEND (even if Cell No already exists)
 *   • Duplicates within file → counted and skipped
 *
 * @returns {{ updated, appended, dupes, skipped }}
 */
function _mergeCustomRows(sheet, importRows) {
  const empty = { updated: 0, appended: 0, dupes: 0, skipped: 0 };
  if (importRows.length === 0) return empty;

  // ── Resolve live column positions ─────────────────────────
  const totalCols  = Math.max(sheet.getLastColumn(), CONFIG.CUSTOM_HEADERS.length);
  const headerVals = sheet.getRange(1, 1, 1, totalCols).getValues()[0];

  const col = name => {
    let i = headerVals.findIndex(h => String(h).trim() === name);
    if (i === -1) i = headerVals.findIndex(
      h => String(h).toLowerCase().trim() === name.toLowerCase().trim()
    );
    return i;
  };

  const IDX = {
    enable   : col("Enable"),     // A — preserved on update
    userId   : col("User ID"),    // B
    userName : col("User Name"),  // C — updated
    cellNo   : col("Cell No"),    // D — updated
    fee      : col("Fee"),        // E — updated
    payDate  : col("Pay Date"),   // F — updated
    pkg      : col("Package"),    // G — updated
    status   : col("Status"),     // H — preserved on update
    timestamp: col("Timestamp")   // I — preserved on update
  };

  // Warn if any column couldn't be resolved
  Object.entries(IDX).forEach(([name, idx]) => {
    if (idx === -1) Logger.log("⚠️ Merge: column not found in header — " + name);
  });

  // ── Load all existing data into memory in one read ─────────
  const lastRow      = sheet.getLastRow();
  const existingData = lastRow > 1
    ? sheet.getRange(2, 1, lastRow - 1, totalCols).getValues()
    : [];

  // ── Build lookup Map: User ID only ──────────────────────────
  // Cell No is NOT used for matching — same number + different ID = new contact
  const byUserId = new Map(); // normalised user id → index

  for (let i = 0; i < existingData.length; i++) {
    const r   = existingData[i];
    const uid = _normKey(IDX.userId >= 0 ? String(r[IDX.userId] || "") : "");
    if (uid) byUserId.set(uid, i);
  }

  // ── Process each incoming row ──────────────────────────────
  // handledIdx   : existingData indexes already touched this run (detect same-row dupes)
  // handledKeys  : normalised keys already handled this run (detect new-row dupes)
  const handledIdx  = new Set();
  const handledKeys = new Set();

  let updated = 0, appended = 0, dupes = 0, skipped = 0;
  const toAppend = []; // new rows collected for batch write

  for (const rowObj of importRows) {
    const cellNo = String(rowObj["Cell No"] || "").trim();
    const userId = String(rowObj["User ID"] || "").trim();
    const nCell  = _normKey(cellNo);
    const nId    = _normKey(userId);

    // Require User ID (the sole match key)
    if (!nId) {
      Logger.log("Merge: skipped — User ID is blank (required for matching).");
      skipped++;
      continue;
    }

    // Detect duplicates within this import run — by User ID only
    if (handledKeys.has(nId)) {
      Logger.log("Merge: duplicate User ID in file — UserID=" + userId + " (skipped).");
      dupes++;
      continue;
    }

    // Find matching existing row by User ID only
    let existIdx = -1;
    if (nId && byUserId.has(nId)) existIdx = byUserId.get(nId);

    if (existIdx !== -1) {
      // ── UPDATE existing row ──────────────────────────────
      if (handledIdx.has(existIdx)) {
        // Two incoming rows matched the same existing row — second is a dupe
        Logger.log("Merge: duplicate maps to same existing row — CellNo=" + cellNo + " / UserID=" + userId + " (skipped).");
        dupes++;
        continue;
      }

      const row = existingData[existIdx];

      // Overwrite data fields (Fee=0 is valid and will be written)
      if (IDX.userName >= 0) row[IDX.userName] = rowObj["User Name"];
      if (IDX.fee      >= 0) row[IDX.fee]      = rowObj["Fee"];
      if (IDX.payDate  >= 0) row[IDX.payDate]  = rowObj["Pay Date"];
      if (IDX.pkg      >= 0) row[IDX.pkg]      = rowObj["Package"];
      // Only update keys if new value is non-blank (don't wipe existing key with empty)
      if (IDX.cellNo >= 0 && cellNo) row[IDX.cellNo] = cellNo;
      if (IDX.userId >= 0 && userId) row[IDX.userId] = userId;
      // Enable, Status, Timestamp → NOT touched (preserved as-is)

      // Write updated row back to sheet immediately (single-row write)
      sheet.getRange(existIdx + 2, 1, 1, totalCols).setValues([row]);

      byUserId.set(nId, existIdx); // refresh map with updated ID
      handledIdx.add(existIdx);
      handledKeys.add(nId);

      updated++;

    } else {
      // ── APPEND new row ───────────────────────────────────
      const newRow = new Array(totalCols).fill("");
      if (IDX.enable   >= 0) newRow[IDX.enable]   = true; // Enable = TRUE for new contacts
      if (IDX.userId   >= 0) newRow[IDX.userId]   = userId;
      if (IDX.userName >= 0) newRow[IDX.userName] = rowObj["User Name"] ?? "";
      if (IDX.cellNo   >= 0) newRow[IDX.cellNo]   = cellNo;
      if (IDX.fee      >= 0) newRow[IDX.fee]      = rowObj["Fee"]       ?? "";
      if (IDX.payDate  >= 0) newRow[IDX.payDate]  = rowObj["Pay Date"]  ?? "";
      if (IDX.pkg      >= 0) newRow[IDX.pkg]      = rowObj["Package"]   ?? "";
      // Status and Timestamp remain "" (blank — managed by messaging engine)

      toAppend.push(newRow);

      const virtualIdx = existingData.length + toAppend.length; // unique per new row
      byUserId.set(nId, virtualIdx); // prevent same-file duplicate from being appended twice
      handledKeys.add(nId);

      appended++;
    }
  }

  // ── Batch-write all new rows at once ──────────────────────
  if (toAppend.length > 0) {
    const startRow = sheet.getLastRow() + 1;
    sheet.getRange(startRow, 1, toAppend.length, totalCols).setValues(toAppend);

    // Apply checkbox validation to Enable column for new rows
    if (IDX.enable >= 0) {
      sheet.getRange(startRow, IDX.enable + 1, toAppend.length, 1)
           .insertCheckboxes()
           .setValue(true);
    }
  }

  return { updated, appended, dupes, skipped };
}

// ── KEY NORMALISER ───────────────────────────────────────────
/**
 * Strips whitespace, dashes, parentheses, dots and plus signs then
 * lowercases — used to compare Cell No and User ID values consistently.
 */
function _normKey(val) {
  return String(val || "").trim().toLowerCase().replace(/[\s\-\(\)\+\.]/g, "");
}

// ── ERROR LOGGING ────────────────────────────────────────────
function _logError(logSheet, source, message) {
  logSheet.appendRow([new Date(), source, message]);
}

// ── TRIGGER MANAGEMENT ───────────────────────────────────────
function createSyncTrigger() {
  const fn = "syncContactsFromDrive";
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === fn) ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger(fn).timeBased().everyMinutes(CONFIG.TRIGGER_MINUTES).create();
  Logger.log("Sync trigger set: every " + CONFIG.TRIGGER_MINUTES + " min.");
}

function removeSyncTrigger() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === "syncContactsFromDrive") ScriptApp.deleteTrigger(t);
  });
  Logger.log("Sync trigger removed.");
}

function resetProcessedFiles() {
  PropertiesService.getScriptProperties().deleteProperty(CONFIG.PROCESSED_KEY);
  Logger.log("Processed list cleared — all files will re-import on next run.");
}
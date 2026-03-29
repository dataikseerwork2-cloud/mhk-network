// /**
//  * ════════════════════════════════════════════════════════════════════════════
//  * 5_CustomMessaging.gs — Bulk Custom Message Engine
//  * ════════════════════════════════════════════════════════════════════════════
//  *
//  * BULK CONTACTS SHEET COLUMNS (A–J)
//  * ─────────────────────────────────────────────────────────────────────────
//  *   A  Enable     ← checkbox: TRUE = include in bulk send
//  *   B  User ID
//  *   C  User Name
//  *   D  Cell No
//  *   E  Fee
//  *   F  Pay Date
//  *   G  Package
//  *   H  Status     ← "Sent" / "Failed" written after send
//  *   I  Timestamp  ← "dd-MM-yyyy HH:mm:ss" written after send
//  *   J  Queue      ← live queue position: 1=next, 2,3… blank=not queued
//  *
//  * All column access is header-based via _buildColMap() (defined in
//  * 3_Orchestration.gs and shared across the whole project).
//  * No const CC_* fixed-index constants — moving a column never breaks the script.
//  *
//  * MESSAGE TEMPLATE
//  * ─────────────────────────────────────────────────────────────────────────
//  *   Source : Message sheet → cell B3
//  *   Placeholders : {User Name} {User ID} {Package} {Fee} {Pay Date}
//  */

// // ─────────────────────────────────────────────────────────────
// // NOTE: All values that were previously top-level consts are
// // now inlined directly in the functions that use them.
// // This avoids "Identifier already declared" errors when GAS
// // compiles all .gs files into one shared global scope.
// // ─────────────────────────────────────────────────────────────

// // ═════════════════════════════════════════════════════════════
// // 1. ENTRY POINT — called from menu "Bulk Message"
// // ═════════════════════════════════════════════════════════════

// function sendCustomContactMessages() {
//   const ui    = SpreadsheetApp.getUi();
//   const sheet = findSheet("bulk contacts");
//   if (!sheet) {
//     ui.alert("❌ Error", "Bulk Contacts sheet not found.", ui.ButtonSet.OK);
//     return;
//   }

//   _ensureCustomQueueHeader(sheet);

//   const lastRow = sheet.getLastRow();
//   if (lastRow < 2) {
//     ui.alert("❌ No Contacts", "Bulk Contacts sheet has no data rows.", ui.ButtonSet.OK);
//     return;
//   }

//   // ── Build header map ──────────────────────────────────────
//   const col = _buildColMap(sheet);
//   const queueColIdx = col["Queue"];
//   if (queueColIdx === undefined) {
//     ui.alert("❌ Error", "Queue column not found in Bulk Contacts sheet.", ui.ButtonSet.OK);
//     return;
//   }

//   // ── Guard: block if Queue column already has active positions ─
//   const qColVals      = sheet.getRange(2, queueColIdx + 1, lastRow - 1, 1).getValues();
//   const alreadyActive = qColVals.some(r => r[0] !== "" && r[0] !== null && Number(r[0]) > 0);
//   if (alreadyActive) {
//     ui.alert(
//       "⚠️ Already Sending",
//       "A bulk message session is already active (queue visible in Queue column).\n\n" +
//       "Use \"Stop Sending Messages\" from the menu to cancel it first.",
//       ui.ButtonSet.OK
//     );
//     return;
//   }

//   // ── Validate template ─────────────────────────────────────
//   const template = _getCustomTemplate();
//   if (!template) {
//     ui.alert(
//       "❌ Template Missing",
//       "No message template found in Message sheet cell B3.\n\nPlease add your template there first.",
//       ui.ButtonSet.OK
//     );
//     return;
//   }

//   const totalCols = Math.max(sheet.getLastColumn(), 10); // 10 = number of Bulk Contacts columns
//   const data      = sheet.getRange(1, 1, lastRow, totalCols).getValues();

//   // ── Collect eligible rows ─────────────────────────────────
//   const eligible = [];

//   for (let r = 1; r < data.length; r++) {
//     const row = data[r];
//     if (row.every(c => c === "" || c === null || c === undefined)) continue;

//     // Enable gate
//     if (row[col["Enable"]] !== true) {
//       Logger.log("Row " + (r + 1) + ": skipped — Enable unchecked.");
//       continue;
//     }

//     // Skip rows where Status is already filled
//     const status = String(row[col["Status"]] || "").trim();
//     if (status !== "") {
//       Logger.log("Row " + (r + 1) + ": skipped — Status already set ('" + status + "').");
//       continue;
//     }

//     const rawPhone = String(row[col["Cell No"]] || "").trim();
//     const userId   = String(row[col["User ID"]] || "").trim();
//     const phone    = _normPhone(rawPhone);
//     if (!phone) {
//       Logger.log("Row " + (r + 1) + ": invalid phone — " + rawPhone);
//       _logCustom("Invalid phone '" + rawPhone + "' | User ID: " + userId + " | Row: " + (r + 1));
//       continue;
//     }

//     const position = eligible.length + 1;
//     Logger.log("Row " + (r + 1) + ": eligible — Queue position " + position);
//     eligible.push({ sheetRow: r + 1, position });
//   }

//   if (eligible.length === 0) {
//     ui.alert(
//       "✅ Nothing to Send",
//       "All contacts have already been sent messages, or there are no valid contacts.",
//       ui.ButtonSet.OK
//     );
//     return;
//   }

//   // ── Build time estimate popup ─────────────────────────────
//   const count     = eligible.length;
//   const tierCount = Math.ceil(count / 100);
//   const totalMins = count * 5;
//   const hours     = Math.floor(totalMins / 60);
//   const mins      = totalMins % 60;
//   const timeStr   = hours > 0
//     ? "~" + hours + " hour" + (hours > 1 ? "s" : "") + (mins > 0 ? " " + mins + " min" : "")
//     : "~" + mins + " min";

//   let popupMessage;
//   if (tierCount === 1) {
//     popupMessage =
//       "You are about to send messages to " + count + " contact(s).\n\n" +
//       "Estimated sending time: " + timeStr + "\n\n" +
//       "Messages sent with random 2–8 min delays to maintain human-like behaviour.\n\n" +
//       "Queue will be visible in the Queue column of the Bulk Contacts sheet.\n\n" +
//       "Click OK to start, or Cancel to abort.";
//   } else {
//     let tierLines = "";
//     for (let t = 0; t < tierCount; t++) {
//       const tCount = Math.min(100, count - t * 100);
//       const tMins  = tCount * 5;
//       const tH     = Math.floor(tMins / 60);
//       const tM     = tMins % 60;
//       const tStr   = tH > 0 ? "~" + tH + "h " + (tM > 0 ? tM + "m" : "") : "~" + tM + "m";
//       tierLines += "  Tier " + (t + 1) + " → " + tCount + " contacts (" + tStr + ")\n";
//     }
//     popupMessage =
//       "⚠️ Large list (" + count + " contacts) — " + tierCount + " tier(s):\n\n" +
//       tierLines +
//       "\nTotal estimated time: " + timeStr + "\n\n" +
//       "Queue visible in Queue column of Bulk Contacts sheet.\n\n" +
//       "Click OK to start, or Cancel to abort.";
//   }

//   const response = ui.alert("📤 Bulk Message", popupMessage, ui.ButtonSet.OK_CANCEL);
//   if (response !== ui.Button.OK) {
//     Logger.log("User cancelled bulk message send.");
//     return;
//   }

//   // ── Write queue positions ─────────────────────────────────
//   for (const item of eligible) {
//     sheet.getRange(item.sheetRow, queueColIdx + 1).setValue(item.position);
//     Logger.log("Queue position " + item.position + " → row " + item.sheetRow);
//   }

//   Logger.log("✅ Bulk queue built — " + count + " contact(s). Firing first dispatch.");
//   _nextCustomDispatch();
// }

// // ═════════════════════════════════════════════════════════════
// // 2. DISPATCHER — fired by each random-delay one-shot trigger
// // ═════════════════════════════════════════════════════════════

// function dispatchNextCustomMessage() {
//   const sheet = findSheet("bulk contacts");
//   if (!sheet) { _logCustom("Bulk Contacts sheet not found in dispatcher."); return; }

//   const lastRow = sheet.getLastRow();
//   if (lastRow < 2) { Logger.log("Custom dispatcher: no data rows."); return; }

//   // ── Build header map ──────────────────────────────────────
//   const col = _buildColMap(sheet);
//   const queueColIdx = col["Queue"];
//   if (queueColIdx === undefined) {
//     _logCustom("Queue column not found in Bulk Contacts — cannot dispatch.");
//     return;
//   }
//   const queueCol1 = queueColIdx + 1; // 1-based for getRange

//   const totalCols = Math.max(sheet.getLastColumn(), 10); // 10 = number of Bulk Contacts columns
//   const data      = sheet.getRange(2, 1, lastRow - 1, totalCols).getValues();

//   // ── Step 1: Find the row with Queue = 1 ──────────────────
//   let targetIdx = -1;
//   for (let i = 0; i < data.length; i++) {
//     if (parseInt(data[i][queueColIdx], 10) === 1) { targetIdx = i; break; }
//   }

//   if (targetIdx === -1) {
//     Logger.log("Custom dispatcher: no row with Queue=1. Queue is empty.");
//     return;
//   }

//   const row      = data[targetIdx];
//   const sheetRow = targetIdx + 2; // 1-based

//   // ── Read contact fields by header name ────────────────────
//   const userId   = String(row[col["User ID"]]   || "").trim();
//   const userName = String(row[col["User Name"]] || "").trim();
//   const rawPhone = String(row[col["Cell No"]]   || "").trim();
//   const fee      = String(row[col["Fee"]]       || "").trim();
//   const payDay   = row[col["Pay Date"]];
//   const pkg      = String(row[col["Package"]]   || "").trim();

//   const phone = _normPhone(rawPhone);
//   if (!phone) {
//     Logger.log("❌ Custom dispatcher: invalid phone row " + sheetRow + " — " + rawPhone + ". Skipping.");
//     _logCustom("Invalid phone '" + rawPhone + "' | Row " + sheetRow + " | Skipped at dispatch.");
//     const remaining = _shiftCustomQueue(sheet, sheetRow, queueCol1);
//     Logger.log("Queue shifted — " + remaining + " contact(s) remaining.");
//     if (remaining > 0) _nextCustomDispatch();
//     return;
//   }

//   // ── Step 2: Get template ──────────────────────────────────
//   const template = _getCustomTemplate();
//   if (!template) {
//     Logger.log("❌ Custom template empty — cannot send to " + userName);
//     _logCustom("Template empty. Could not send to " + userName + " (row " + sheetRow + ")");
//     _writeCustomStatus(sheet, sheetRow, col, "Failed — template empty", null);
//     const remaining = _shiftCustomQueue(sheet, sheetRow, queueCol1);
//     Logger.log("Queue shifted — " + remaining + " contact(s) remaining.");
//     if (remaining > 0) _nextCustomDispatch();
//     return;
//   }

//   // ── Build message ─────────────────────────────────────────
//   const tz           = Session.getScriptTimeZone();
//   const today        = new Date();
//   const payDayNum    = parseInt(payDay, 10);
//   const payDateLabel = !isNaN(payDayNum)
//     ? payDayNum + " " + Utilities.formatDate(today, tz, "MMMM yyyy")
//     : String(payDay || "").trim();

//   const message = template
//     .replace(/\{User Name\}/gi, userName)
//     .replace(/\{User ID\}/gi,   userId)
//     .replace(/\{Package\}/gi,   pkg)
//     .replace(/\{Fee\}/gi,       fee)
//     .replace(/\{Pay Date\}/gi,  payDateLabel);

//   Logger.log("Custom dispatching → " + userName + " | " + rawPhone + " | row " + sheetRow);
//   Logger.log("Message:\n" + message);

//   // ── Step 3: Send ──────────────────────────────────────────
//   const result    = sendWhatsAppMessage(phone, message);
//   const timestamp = Utilities.formatDate(today, tz, "dd-MM-yyyy HH:mm:ss");

//   // ── Step 4: Write Status + Timestamp ─────────────────────
//   if (result.success) {
//     _writeCustomStatus(sheet, sheetRow, col, "Sent", timestamp);
//     Logger.log("✅ Custom message sent → " + userName + " | " + timestamp);
//   } else {
//     _writeCustomStatus(sheet, sheetRow, col, "Failed", timestamp);
//     Logger.log("❌ Custom send failed → " + userName + " | " + result.error);
//     _logCustom("Send failed | " + userName + " | " + phone + " | " + result.error);
//   }

//   // ── Step 5: Shift queue ───────────────────────────────────
//   const remaining = _shiftCustomQueue(sheet, sheetRow, queueCol1);
//   Logger.log("Queue shifted — " + remaining + " contact(s) still pending.");

//   if (remaining > 0) {
//     _nextCustomDispatch();
//   } else {
//     Logger.log("✅ All bulk messages dispatched. Queue column is now fully cleared.");
//   }
// }

// // ═════════════════════════════════════════════════════════════
// // 3. QUEUE SHIFT HELPER
// // ═════════════════════════════════════════════════════════════

// /**
//  * After dispatching `sentSheetRow` (1-based):
//  *   • Clears that row's Queue value
//  *   • Decrements all other queued rows by 1  (2→1, 3→2, …)
//  * Returns the count of rows still queued.
//  * @param {Sheet}  sheet
//  * @param {number} sentSheetRow - 1-based sheet row just dispatched
//  * @param {number} queueCol1   - 1-based column number of the Queue column
//  */
// function _shiftCustomQueue(sheet, sentSheetRow, queueCol1) {
//   const lastRow = sheet.getLastRow();
//   if (lastRow < 2) return 0;

//   const range = sheet.getRange(2, queueCol1, lastRow - 1, 1);
//   const vals  = range.getValues();
//   let remaining = 0;

//   for (let i = 0; i < vals.length; i++) {
//     const thisSheetRow = i + 2;
//     const q = parseInt(vals[i][0], 10);

//     if (thisSheetRow === sentSheetRow) {
//       vals[i][0] = ""; // clear the just-sent row
//       Logger.log("Queue cleared for row " + thisSheetRow + " (just sent).");
//     } else if (!isNaN(q) && q > 0) {
//       const newPos = q - 1; // shift down
//       vals[i][0]   = newPos > 0 ? newPos : "";
//       if (newPos > 0) {
//         remaining++;
//         Logger.log("Queue shifted: row " + thisSheetRow + " → position " + newPos);
//       }
//     }
//   }

//   range.setValues(vals);
//   return remaining;
// }

// // ═════════════════════════════════════════════════════════════
// // 4. STOP ALL MESSAGING
// // ═════════════════════════════════════════════════════════════

// /**
//  * Stops BOTH the reminder engine and the bulk messaging engine.
//  * Clears Queue columns in both sheets and deletes all dispatch triggers.
//  * Called from the "Stop Sending Messages" menu button.
//  */
// function stopAllMessaging() {
//   let cleared = 0;

//   // ── Clear Queue column in Schedule Contacts (header-based) ─
//   const contactSheet = findSheet("schedule contacts");
//   if (contactSheet && contactSheet.getLastRow() > 1) {
//     const scHeaders  = contactSheet.getRange(1, 1, 1, contactSheet.getLastColumn()).getValues()[0];
//     const scQueueCol = scHeaders.findIndex(h => String(h).trim() === "Queue");
//     if (scQueueCol !== -1) {
//       const n = contactSheet.getLastRow() - 1;
//       contactSheet.getRange(2, scQueueCol + 1, n, 1).clearContent();
//       cleared += n;
//       Logger.log("Cleared " + n + " Queue value(s) from Schedule Contacts (col " + (scQueueCol + 1) + ").");
//     } else {
//       Logger.log("⚠️ Queue column not found in Schedule Contacts — nothing cleared.");
//     }
//   }

//   // ── Clear Queue column in Bulk Contacts (header-based) ─────
//   const customSheet = findSheet("bulk contacts");
//   if (customSheet && customSheet.getLastRow() > 1) {
//     const bcHeaders  = customSheet.getRange(1, 1, 1, customSheet.getLastColumn()).getValues()[0];
//     const bcQueueCol = bcHeaders.findIndex(h => String(h).trim() === "Queue");
//     if (bcQueueCol !== -1) {
//       const n = customSheet.getLastRow() - 1;
//       customSheet.getRange(2, bcQueueCol + 1, n, 1).clearContent();
//       cleared += n;
//       Logger.log("Cleared " + n + " Queue value(s) from Bulk Contacts (col " + (bcQueueCol + 1) + ").");
//     } else {
//       Logger.log("⚠️ Queue column not found in Bulk Contacts — nothing cleared.");
//     }
//   }

//   // ── Delete all dispatch triggers ──────────────────────────
//   const dispatchFns = ["dispatchNextReminder", "dispatchNextCustomMessage"];
//   let triggers = 0;
//   ScriptApp.getProjectTriggers().forEach(t => {
//     if (dispatchFns.includes(t.getHandlerFunction())) {
//       ScriptApp.deleteTrigger(t);
//       triggers++;
//     }
//   });

//   SpreadsheetApp.getUi().alert(
//     "🛑 Stopped",
//     "All messaging has been stopped.\n\n" +
//     triggers + " dispatch trigger(s) removed.\n" +
//     "Queue columns cleared in both sheets.",
//     SpreadsheetApp.getUi().ButtonSet.OK
//   );
//   Logger.log("stopAllMessaging: cleared queue columns and removed " + triggers + " trigger(s).");
// }

// // ═════════════════════════════════════════════════════════════
// // 5. TRIGGER HELPER
// // ═════════════════════════════════════════════════════════════

// function _nextCustomDispatch() {
//   ScriptApp.getProjectTriggers().forEach(t => {
//     if (t.getHandlerFunction() === "dispatchNextCustomMessage") ScriptApp.deleteTrigger(t);
//   });
//   const customDelays = [120, 180, 240, 300, 360, 420, 480];
//   const sec = customDelays[Math.floor(Math.random() * customDelays.length)];
//   ScriptApp.newTrigger("dispatchNextCustomMessage").timeBased().after(sec * 1000).create();
//   Logger.log("⏱️ Next bulk dispatch in " + sec + "s (~" + Math.round(sec / 60) + " min)");
// }

// // ═════════════════════════════════════════════════════════════
// // 6. HELPERS
// // ═════════════════════════════════════════════════════════════

// /** Reads the bulk message template from Message sheet cell B3. */
// function _getCustomTemplate() {
//   const sheet = findSheet("message");
//   if (!sheet) { Logger.log("❌ Message sheet not found."); return ""; }
//   const val = String(sheet.getRange("B3").getValue() || "").trim();
//   Logger.log("📝 Custom template from B3: " + val.substring(0, 80) + (val.length > 80 ? "..." : ""));
//   return val;
// }

// /**
//  * Writes Status (col H) and Timestamp (col I) for a given row.
//  * Uses header-based column map — col["Status"] and col["Timestamp"].
//  * Queue column is managed exclusively by _shiftCustomQueue.
//  */
// function _writeCustomStatus(sheet, rowIndex, col, status, timestamp) {
//   try {
//     const statusIdx = col["Status"];
//     const tsIdx     = col["Timestamp"];
//     if (statusIdx !== undefined)
//       sheet.getRange(rowIndex, statusIdx + 1).setValue(status);
//     if (tsIdx !== undefined && timestamp) {
//       const tsRange = sheet.getRange(rowIndex, tsIdx + 1);
//       tsRange.setNumberFormat("@");  // force plain text — prevents GAS date auto-conversion
//       tsRange.setValue(timestamp);
//     }
//     Logger.log("📝 Bulk Contacts row " + rowIndex + " → Status=" + status +
//       (timestamp ? " | TS=" + timestamp : ""));
//   } catch (e) {
//     Logger.log("❌ Custom status write error row " + rowIndex + ": " + e.message);
//   }
// }

// /**
//  * Ensures the Queue header exists in the Bulk Contacts sheet.
//  * Only writes the cell if the header is missing or incorrect.
//  */
// function _ensureCustomQueueHeader(sheet) {
//   const bcHeaders = [
//     "Enable", "User ID", "User Name", "Cell No",
//     "Fee", "Pay Date", "Package",
//     "Status", "Timestamp", "Queue"
//   ];
//   const totalCols = Math.max(sheet.getLastColumn(), bcHeaders.length);
//   const headers   = sheet.getRange(1, 1, 1, totalCols).getValues()[0];
//   bcHeaders.forEach((name, i) => {
//     if (String(headers[i] || "").trim() !== name) {
//       sheet.getRange(1, i + 1).setValue(name).setFontWeight("bold");
//       Logger.log("Bulk Contacts: header col " + (i + 1) + " → " + name);
//     }
//   });
// }

// /** Appends an error row to the Logs sheet. */
// function _logCustom(message) {
//   const ss  = SpreadsheetApp.getActiveSpreadsheet();
//   let   log = ss.getSheetByName("Logs");
//   if (!log) {
//     log = ss.insertSheet("Logs");
//     log.getRange(1, 1, 1, 3)
//        .setValues([["Timestamp", "Error Message", "Details"]])
//        .setFontWeight("bold");
//   }
//   log.appendRow([new Date(), "[Custom] " + message, ""]);
// }

// // ═════════════════════════════════════════════════════════════
// // 7. MANUAL UTILITIES
// // ═════════════════════════════════════════════════════════════

// /**
//  * Resets Status, Timestamp and Queue columns in Bulk Contacts
//  * so all rows can be re-sent next time Bulk Message is triggered.
//  */
// function resetCustomContactsStatus() {
//   const ui    = SpreadsheetApp.getUi();
//   const sheet = findSheet("bulk contacts");
//   if (!sheet) { ui.alert("Bulk Contacts sheet not found."); return; }

//   const lastRow = sheet.getLastRow();
//   if (lastRow < 2) { ui.alert("No data rows to reset."); return; }

//   const confirm = ui.alert(
//     "⚠️ Reset Status",
//     "This will clear Status, Timestamp, and Queue columns for all " +
//     (lastRow - 1) + " contact(s).\n\nContinue?",
//     ui.ButtonSet.OK_CANCEL
//   );
//   if (confirm !== ui.Button.OK) return;

//   // Find Status, Timestamp, Queue columns by header name
//   const col = _buildColMap(sheet);
//   const statusIdx = col["Status"];
//   const tsIdx     = col["Timestamp"];
//   const qIdx      = col["Queue"];

//   // Clear each found column individually (non-destructive to other columns)
//   [statusIdx, tsIdx, qIdx].forEach(idx => {
//     if (idx !== undefined) {
//       sheet.getRange(2, idx + 1, lastRow - 1, 1).clearContent();
//     }
//   });

//   ui.alert("✅ Done", "Status, Timestamp, and Queue columns have been cleared.", ui.ButtonSet.OK);
//   Logger.log("resetCustomContactsStatus: cleared " + (lastRow - 1) + " row(s).");
// }

/**
 * ════════════════════════════════════════════════════════════════════════════
 * 5_CustomMessaging.gs — Bulk Custom Message Engine
 * ════════════════════════════════════════════════════════════════════════════
 *
 * BULK CONTACTS SHEET COLUMNS (A–J)
 * ─────────────────────────────────────────────────────────────────────────
 *   A  Enable     ← checkbox: TRUE = include in bulk send
 *   B  User ID
 *   C  User Name
 *   D  Cell No
 *   E  Fee
 *   F  Pay Date
 *   G  Package
 *   H  Status     ← "Sent" / "Failed" written after send
 *   I  Timestamp  ← "dd-MM-yyyy HH:mm:ss" written after send
 *   J  Queue      ← live queue position: 1=next, 2,3… blank=not queued
 *
 * All column access is header-based via _buildColMap() (defined in
 * 3_Orchestration.gs and shared across the whole project).
 * No const CC_* fixed-index constants — moving a column never breaks the script.
 *
 * MESSAGE TEMPLATE
 * ─────────────────────────────────────────────────────────────────────────
 *   Source : Message sheet → cell B3
 *   Placeholders : {User Name} {User ID} {Package} {Fee} {Pay Date}
 */

// ─────────────────────────────────────────────────────────────
// NOTE: All values that were previously top-level consts are
// now inlined directly in the functions that use them.
// This avoids "Identifier already declared" errors when GAS
// compiles all .gs files into one shared global scope.
// ─────────────────────────────────────────────────────────────

// ═════════════════════════════════════════════════════════════
// 1. ENTRY POINT — called from menu "Bulk Message"
// ═════════════════════════════════════════════════════════════

function sendCustomContactMessages() {
  const ui    = SpreadsheetApp.getUi();
  const sheet = findSheet("bulk contacts");
  if (!sheet) {
    ui.alert("❌ Error", "Bulk Contacts sheet not found.", ui.ButtonSet.OK);
    return;
  }

  _ensureCustomQueueHeader(sheet);

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    ui.alert("❌ No Contacts", "Bulk Contacts sheet has no data rows.", ui.ButtonSet.OK);
    return;
  }

  // ── Build header map ──────────────────────────────────────
  const col = _buildColMap(sheet);
  const queueColIdx = col["Queue"];
  if (queueColIdx === undefined) {
    ui.alert("❌ Error", "Queue column not found in Bulk Contacts sheet.", ui.ButtonSet.OK);
    return;
  }

  // ── Guard: block if Queue column already has active positions ─
  const qColVals      = sheet.getRange(2, queueColIdx + 1, lastRow - 1, 1).getValues();
  const alreadyActive = qColVals.some(r => r[0] !== "" && r[0] !== null && Number(r[0]) > 0);
  if (alreadyActive) {
    ui.alert(
      "⚠️ Already Sending",
      "A bulk message session is already active (queue visible in Queue column).\n\n" +
      "Use \"Stop Sending Messages\" from the menu to cancel it first.",
      ui.ButtonSet.OK
    );
    return;
  }

  // ── Validate template ─────────────────────────────────────
  const template = _getCustomTemplate();
  if (!template) {
    ui.alert(
      "❌ Template Missing",
      "No message template found in Message sheet cell B3.\n\nPlease add your template there first.",
      ui.ButtonSet.OK
    );
    return;
  }

  const totalCols = Math.max(sheet.getLastColumn(), 10); // 10 = number of Bulk Contacts columns
  const data      = sheet.getRange(1, 1, lastRow, totalCols).getValues();

  // ── Collect eligible rows ─────────────────────────────────
  const eligible = [];

  for (let r = 1; r < data.length; r++) {
    const row = data[r];
    if (row.every(c => c === "" || c === null || c === undefined)) continue;

    // Enable gate
    if (row[col["Enable"]] !== true) {
      Logger.log("Row " + (r + 1) + ": skipped — Enable unchecked.");
      continue;
    }

    // Skip rows where Status is already filled
    const status = String(row[col["Status"]] || "").trim();
    if (status !== "") {
      Logger.log("Row " + (r + 1) + ": skipped — Status already set ('" + status + "').");
      continue;
    }

    const rawPhone = String(row[col["Cell No"]] || "").trim();
    const userId   = String(row[col["User ID"]] || "").trim();
    const phone    = _normPhone(rawPhone);
    if (!phone) {
      Logger.log("Row " + (r + 1) + ": invalid phone — " + rawPhone);
      _logCustom("Invalid phone '" + rawPhone + "' | User ID: " + userId + " | Row: " + (r + 1));
      continue;
    }

    const position = eligible.length + 1;
    Logger.log("Row " + (r + 1) + ": eligible — Queue position " + position);
    eligible.push({ sheetRow: r + 1, position });
  }

  if (eligible.length === 0) {
    ui.alert(
      "✅ Nothing to Send",
      "All contacts have already been sent messages, or there are no valid contacts.",
      ui.ButtonSet.OK
    );
    return;
  }

  // ── Build time estimate popup ─────────────────────────────
  const count     = eligible.length;
  const tierCount = Math.ceil(count / 100);
  const totalMins = count * 5;
  const hours     = Math.floor(totalMins / 60);
  const mins      = totalMins % 60;
  const timeStr   = hours > 0
    ? "~" + hours + " hour" + (hours > 1 ? "s" : "") + (mins > 0 ? " " + mins + " min" : "")
    : "~" + mins + " min";

  let popupMessage;
  if (tierCount === 1) {
    popupMessage =
      "You are about to send messages to " + count + " contact(s).\n\n" +
      "Estimated sending time: " + timeStr + "\n\n" +
      "Messages sent with random 2–8 min delays to maintain human-like behaviour.\n\n" +
      "Queue will be visible in the Queue column of the Bulk Contacts sheet.\n\n" +
      "Click OK to start, or Cancel to abort.";
  } else {
    let tierLines = "";
    for (let t = 0; t < tierCount; t++) {
      const tCount = Math.min(100, count - t * 100);
      const tMins  = tCount * 5;
      const tH     = Math.floor(tMins / 60);
      const tM     = tMins % 60;
      const tStr   = tH > 0 ? "~" + tH + "h " + (tM > 0 ? tM + "m" : "") : "~" + tM + "m";
      tierLines += "  Tier " + (t + 1) + " → " + tCount + " contacts (" + tStr + ")\n";
    }
    popupMessage =
      "⚠️ Large list (" + count + " contacts) — " + tierCount + " tier(s):\n\n" +
      tierLines +
      "\nTotal estimated time: " + timeStr + "\n\n" +
      "Queue visible in Queue column of Bulk Contacts sheet.\n\n" +
      "Click OK to start, or Cancel to abort.";
  }

  const response = ui.alert("📤 Bulk Message", popupMessage, ui.ButtonSet.OK_CANCEL);
  if (response !== ui.Button.OK) {
    Logger.log("User cancelled bulk message send.");
    return;
  }

  // ── Write queue positions ─────────────────────────────────
  for (const item of eligible) {
    sheet.getRange(item.sheetRow, queueColIdx + 1).setValue(item.position);
    Logger.log("Queue position " + item.position + " → row " + item.sheetRow);
  }

  Logger.log("✅ Bulk queue built — " + count + " contact(s). Firing first dispatch.");
  _nextCustomDispatch();
}

// ═════════════════════════════════════════════════════════════
// 2. DISPATCHER — fired by each random-delay one-shot trigger
// ═════════════════════════════════════════════════════════════

function dispatchNextCustomMessage() {
  const sheet = findSheet("bulk contacts");
  if (!sheet) { _logCustom("Bulk Contacts sheet not found in dispatcher."); return; }

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) { Logger.log("Custom dispatcher: no data rows."); return; }

  // ── Build header map ──────────────────────────────────────
  const col = _buildColMap(sheet);
  const queueColIdx = col["Queue"];
  if (queueColIdx === undefined) {
    _logCustom("Queue column not found in Bulk Contacts — cannot dispatch.");
    return;
  }
  const queueCol1 = queueColIdx + 1; // 1-based for getRange

  const totalCols = Math.max(sheet.getLastColumn(), 10); // 10 = number of Bulk Contacts columns
  const data      = sheet.getRange(2, 1, lastRow - 1, totalCols).getValues();

  // ── Step 1: Find the row with Queue = 1 ──────────────────
  let targetIdx = -1;
  for (let i = 0; i < data.length; i++) {
    if (parseInt(data[i][queueColIdx], 10) === 1) { targetIdx = i; break; }
  }

  if (targetIdx === -1) {
    Logger.log("Custom dispatcher: no row with Queue=1. Queue is empty.");
    return;
  }

  const row      = data[targetIdx];
  const sheetRow = targetIdx + 2; // 1-based

  // ── Read contact fields by header name ────────────────────
  const userId   = String(row[col["User ID"]]   || "").trim();
  const userName = String(row[col["User Name"]] || "").trim();
  const rawPhone = String(row[col["Cell No"]]   || "").trim();
  const fee      = String(row[col["Fee"]]       || "").trim();
  const payDay   = row[col["Pay Date"]];
  const pkg      = String(row[col["Package"]]   || "").trim();

  const phone = _normPhone(rawPhone);
  if (!phone) {
    Logger.log("❌ Custom dispatcher: invalid phone row " + sheetRow + " — " + rawPhone + ". Skipping.");
    _logCustom("Invalid phone '" + rawPhone + "' | Row " + sheetRow + " | Skipped at dispatch.");
    const remaining = _shiftCustomQueue(sheet, sheetRow, queueCol1);
    Logger.log("Queue shifted — " + remaining + " contact(s) remaining.");
    if (remaining > 0) _nextCustomDispatch();
    return;
  }

  // ── Step 2: Get template ──────────────────────────────────
  const template = _getCustomTemplate();
  if (!template) {
    Logger.log("❌ Custom template empty — cannot send to " + userName);
    _logCustom("Template empty. Could not send to " + userName + " (row " + sheetRow + ")");
    _writeCustomStatus(sheet, sheetRow, col, "Failed — template empty", null);
    const remaining = _shiftCustomQueue(sheet, sheetRow, queueCol1);
    Logger.log("Queue shifted — " + remaining + " contact(s) remaining.");
    if (remaining > 0) _nextCustomDispatch();
    return;
  }

  // ── Build message ─────────────────────────────────────────
  const tz           = Session.getScriptTimeZone();
  const today        = new Date();
  const payDayNum    = parseInt(payDay, 10);
  const payDateLabel = !isNaN(payDayNum)
    ? payDayNum + " " + Utilities.formatDate(today, tz, "MMMM yyyy")
    : String(payDay || "").trim();

  const message = template
    .replace(/\{User Name\}/gi, userName)
    .replace(/\{User ID\}/gi,   userId)
    .replace(/\{Package\}/gi,   pkg)
    .replace(/\{Fee\}/gi,       fee)
    .replace(/\{Pay Date\}/gi,  payDateLabel);

  Logger.log("Custom dispatching → " + userName + " | " + rawPhone + " | row " + sheetRow);
  Logger.log("Message:\n" + message);

  // ── Step 3: Send ──────────────────────────────────────────
  const result    = sendWhatsAppMessage(phone, message);
  const timestamp = Utilities.formatDate(today, tz, "dd-MM-yyyy HH:mm:ss");

  // ── Step 4: Write Status + Timestamp ─────────────────────
  if (result.success) {
    _writeCustomStatus(sheet, sheetRow, col, "Sent", timestamp);
    Logger.log("✅ Custom message sent → " + userName + " | " + timestamp);
  } else {
    _writeCustomStatus(sheet, sheetRow, col, "Failed", timestamp);
    Logger.log("❌ Custom send failed → " + userName + " | " + result.error);
    _logCustom("Send failed | " + userName + " | " + phone + " | " + result.error);
  }

  // ── Step 5: Shift queue ───────────────────────────────────
  const remaining = _shiftCustomQueue(sheet, sheetRow, queueCol1);
  Logger.log("Queue shifted — " + remaining + " contact(s) still pending.");

  if (remaining > 0) {
    _nextCustomDispatch();
  } else {
    Logger.log("✅ All bulk messages dispatched. Queue column is now fully cleared.");
  }
}

// ═════════════════════════════════════════════════════════════
// 3. QUEUE SHIFT HELPER
// ═════════════════════════════════════════════════════════════

/**
 * After dispatching `sentSheetRow` (1-based):
 *   • Clears that row's Queue value
 *   • Decrements all other queued rows by 1  (2→1, 3→2, …)
 * Returns the count of rows still queued.
 * @param {Sheet}  sheet
 * @param {number} sentSheetRow - 1-based sheet row just dispatched
 * @param {number} queueCol1   - 1-based column number of the Queue column
 */
function _shiftCustomQueue(sheet, sentSheetRow, queueCol1) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return 0;

  const range = sheet.getRange(2, queueCol1, lastRow - 1, 1);
  const vals  = range.getValues();
  let remaining = 0;

  for (let i = 0; i < vals.length; i++) {
    const thisSheetRow = i + 2;
    const q = parseInt(vals[i][0], 10);

    if (thisSheetRow === sentSheetRow) {
      vals[i][0] = ""; // clear the just-sent row
      Logger.log("Queue cleared for row " + thisSheetRow + " (just sent).");
    } else if (!isNaN(q) && q > 0) {
      const newPos = q - 1; // shift down
      vals[i][0]   = newPos > 0 ? newPos : "";
      if (newPos > 0) {
        remaining++;
        Logger.log("Queue shifted: row " + thisSheetRow + " → position " + newPos);
      }
    }
  }

  range.setValues(vals);
  return remaining;
}

// ═════════════════════════════════════════════════════════════
// 4. STOP ALL MESSAGING
// ═════════════════════════════════════════════════════════════

/**
 * Stops BOTH the reminder engine and the bulk messaging engine.
 * Clears Queue columns in both sheets and deletes all dispatch triggers.
 * Called from the "Stop Sending Messages" menu button.
 */
function stopAllMessaging() {
  let cleared = 0;

  // ── Clear Queue column in Schedule Contacts (header-based) ─
  const contactSheet = findSheet("schedule contacts");
  if (contactSheet && contactSheet.getLastRow() > 1) {
    const scHeaders  = contactSheet.getRange(1, 1, 1, contactSheet.getLastColumn()).getValues()[0];
    const scQueueCol = scHeaders.findIndex(h => String(h).trim() === "Queue");
    if (scQueueCol !== -1) {
      const n = contactSheet.getLastRow() - 1;
      contactSheet.getRange(2, scQueueCol + 1, n, 1).clearContent();
      cleared += n;
      Logger.log("Cleared " + n + " Queue value(s) from Schedule Contacts (col " + (scQueueCol + 1) + ").");
    } else {
      Logger.log("⚠️ Queue column not found in Schedule Contacts — nothing cleared.");
    }
  }

  // ── Clear Queue column in Bulk Contacts (header-based) ─────
  const customSheet = findSheet("bulk contacts");
  if (customSheet && customSheet.getLastRow() > 1) {
    const bcHeaders  = customSheet.getRange(1, 1, 1, customSheet.getLastColumn()).getValues()[0];
    const bcQueueCol = bcHeaders.findIndex(h => String(h).trim() === "Queue");
    if (bcQueueCol !== -1) {
      const n = customSheet.getLastRow() - 1;
      customSheet.getRange(2, bcQueueCol + 1, n, 1).clearContent();
      cleared += n;
      Logger.log("Cleared " + n + " Queue value(s) from Bulk Contacts (col " + (bcQueueCol + 1) + ").");
    } else {
      Logger.log("⚠️ Queue column not found in Bulk Contacts — nothing cleared.");
    }
  }

  // ── Delete all dispatch triggers ──────────────────────────
  const dispatchFns = ["checkAndQueueReminders", "dispatchNextReminder", "dispatchNextCustomMessage"];
  let triggers = 0;
  ScriptApp.getProjectTriggers().forEach(t => {
    if (dispatchFns.includes(t.getHandlerFunction())) {
      ScriptApp.deleteTrigger(t);
      triggers++;
    }
  });

  SpreadsheetApp.getUi().alert(
    "🛑 Stopped",
    "All messaging has been stopped.\n\n" +
    triggers + " dispatch trigger(s) removed.\n" +
    "Queue columns cleared in both sheets.",
    SpreadsheetApp.getUi().ButtonSet.OK
  );
  Logger.log("stopAllMessaging: cleared queue columns and removed " + triggers + " trigger(s).");
}

// ═════════════════════════════════════════════════════════════
// 5. TRIGGER HELPER
// ═════════════════════════════════════════════════════════════

function _nextCustomDispatch() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === "dispatchNextCustomMessage") ScriptApp.deleteTrigger(t);
  });
  const customDelays = [120, 180, 240, 300, 360, 420, 480];
  const sec = customDelays[Math.floor(Math.random() * customDelays.length)];
  ScriptApp.newTrigger("dispatchNextCustomMessage").timeBased().after(sec * 1000).create();
  Logger.log("⏱️ Next bulk dispatch in " + sec + "s (~" + Math.round(sec / 60) + " min)");
}

// ═════════════════════════════════════════════════════════════
// 6. HELPERS
// ═════════════════════════════════════════════════════════════

/** Reads the bulk message template from Message sheet cell B3. */
function _getCustomTemplate() {
  const sheet = findSheet("message");
  if (!sheet) { Logger.log("❌ Message sheet not found."); return ""; }
  const val = String(sheet.getRange("B3").getValue() || "").trim();
  Logger.log("📝 Custom template from B3: " + val.substring(0, 80) + (val.length > 80 ? "..." : ""));
  return val;
}

/**
 * Writes Status (col H) and Timestamp (col I) for a given row.
 * Uses header-based column map — col["Status"] and col["Timestamp"].
 * Queue column is managed exclusively by _shiftCustomQueue.
 */
function _writeCustomStatus(sheet, rowIndex, col, status, timestamp) {
  try {
    const statusIdx = col["Status"];
    const tsIdx     = col["Timestamp"];
    if (statusIdx !== undefined)
      sheet.getRange(rowIndex, statusIdx + 1).setValue(status);
    if (tsIdx !== undefined && timestamp) {
      const tsRange = sheet.getRange(rowIndex, tsIdx + 1);
      tsRange.setNumberFormat("@");  // force plain text — prevents GAS date auto-conversion
      tsRange.setValue(timestamp);
    }
    Logger.log("📝 Bulk Contacts row " + rowIndex + " → Status=" + status +
      (timestamp ? " | TS=" + timestamp : ""));
  } catch (e) {
    Logger.log("❌ Custom status write error row " + rowIndex + ": " + e.message);
  }
}

/**
 * Ensures the Queue header exists in the Bulk Contacts sheet.
 * Only writes the cell if the header is missing or incorrect.
 */
function _ensureCustomQueueHeader(sheet) {
  const bcHeaders = [
    "Enable", "User ID", "User Name", "Cell No",
    "Fee", "Pay Date", "Package",
    "Queue", "Status", "Timestamp"
  ];
  const totalCols = Math.max(sheet.getLastColumn(), bcHeaders.length);
  const headers   = sheet.getRange(1, 1, 1, totalCols).getValues()[0];
  bcHeaders.forEach((name, i) => {
    if (String(headers[i] || "").trim() !== name) {
      sheet.getRange(1, i + 1).setValue(name).setFontWeight("bold");
      Logger.log("Bulk Contacts: header col " + (i + 1) + " → " + name);
    }
  });
}

/** Appends an error row to the Logs sheet. */
function _logCustom(message) {
  const ss  = SpreadsheetApp.getActiveSpreadsheet();
  let   log = ss.getSheetByName("Logs");
  if (!log) {
    log = ss.insertSheet("Logs");
    log.getRange(1, 1, 1, 3)
       .setValues([["Timestamp", "Error Message", "Details"]])
       .setFontWeight("bold");
  }
  log.appendRow([new Date(), "[Custom] " + message, ""]);
}

// ═════════════════════════════════════════════════════════════
// 7. MANUAL UTILITIES
// ═════════════════════════════════════════════════════════════

/**
 * Resets Status, Timestamp and Queue columns in Bulk Contacts
 * so all rows can be re-sent next time Bulk Message is triggered.
 */
function resetCustomContactsStatus() {
  const ui    = SpreadsheetApp.getUi();
  const sheet = findSheet("bulk contacts");
  if (!sheet) { ui.alert("Bulk Contacts sheet not found."); return; }

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) { ui.alert("No data rows to reset."); return; }

  const confirm = ui.alert(
    "⚠️ Reset Status",
    "This will clear Status, Timestamp, and Queue columns for all " +
    (lastRow - 1) + " contact(s).\n\nContinue?",
    ui.ButtonSet.OK_CANCEL
  );
  if (confirm !== ui.Button.OK) return;

  // Find Status, Timestamp, Queue columns by header name
  const col = _buildColMap(sheet);
  const statusIdx = col["Status"];
  const tsIdx     = col["Timestamp"];
  const qIdx      = col["Queue"];

  // Clear each found column individually (non-destructive to other columns)
  [statusIdx, tsIdx, qIdx].forEach(idx => {
    if (idx !== undefined) {
      sheet.getRange(2, idx + 1, lastRow - 1, 1).clearContent();
    }
  });

  ui.alert("✅ Done", "Status, Timestamp, and Queue columns have been cleared.", ui.ButtonSet.OK);
  Logger.log("resetCustomContactsStatus: cleared " + (lastRow - 1) + " row(s).");
}
// /**
//  * ════════════════════════════════════════════════════════════════════════════
//  * 3_Orchestration.gs - Reminder Engine + Random-Delay Trigger Chain
//  * ════════════════════════════════════════════════════════════════════════════
//  *
//  * SCHEDULE CONTACTS SHEET COLUMNS (A–L)
//  * ─────────────────────────────────────────────────────────────────────────
//  *   A  Enable
//  *   B  User ID
//  *   C  User Name
//  *   D  Cell No
//  *   E  Fee
//  *   F  Pay Date
//  *   G  Package
//  *   H  Queue                   ← live queue position (1=next … blank=idle)
//  *   I  Pre Reminder Status     ← "Sent" / "Failed"
//  *   J  Pre Reminder Timestamp  ← "dd-MM-yyyy HH:mm:ss"
//  *   K  Post Reminder Status    ← "Sent" / "Failed" / "Paid" / "Closed"
//  *   L  Post Reminder Timestamp ← "dd-MM-yyyy HH:mm:ss"
//  */

// const SC_HEADERS = [
//     "Enable",                   // A
//     "User ID",                  // B
//     "User Name",                // C
//     "Cell No",                  // D
//     "Fee",                      // E
//     "Pay Date",                 // F
//     "Package",                  // G
//     "Queue",                    // H
//     "Pre Reminder Status",      // I
//     "Pre Reminder Timestamp",   // J
//     "Post Reminder Status",     // K
//     "Post Reminder Timestamp"   // L
// ];

// // ═════════════════════════════════════════════════════════════
// // 1. CYCLE HELPER
// // ═════════════════════════════════════════════════════════════

// function _checkCycle(payDayNum, payDateReminder, dueReminder, repeatDue) {
//     const today = new Date();
//     today.setHours(0,0,0,0);
//     const todayTime = today.getTime();
    
//     // Evaluate across adjacent months to catch boundaries safely
//     let candidates = [
//         new Date(today.getFullYear(), today.getMonth() - 1, payDayNum, 0,0,0,0),
//         new Date(today.getFullYear(), today.getMonth(), payDayNum, 0,0,0,0),
//         new Date(today.getFullYear(), today.getMonth() + 1, payDayNum, 0,0,0,0)
//     ];
    
//     for (const cPayDate of candidates) {
//         let preDate = new Date(cPayDate.getTime());
//         preDate.setDate(preDate.getDate() - payDateReminder);
        
//         let firstPostDate = new Date(cPayDate.getTime());
//         firstPostDate.setDate(firstPostDate.getDate() + dueReminder);
        
//         let cycleEndDate = new Date(firstPostDate.getTime());
//         cycleEndDate.setDate(cycleEndDate.getDate() + 21); // Strictly 21 day recurrent cycle
        
//         if (payDateReminder > 0 && todayTime === preDate.getTime()) {
//             return "PAY_REMINDER";
//         }
        
//         if (dueReminder > 0 && todayTime >= firstPostDate.getTime() && todayTime <= cycleEndDate.getTime()) {
//             let daysDiff = Math.floor((todayTime - firstPostDate.getTime()) / 86400000);
//             if (daysDiff === 0 || (repeatDue > 0 && daysDiff % repeatDue === 0)) {
//                 return "DUE_REMINDER";
//             } else {
//                 return "DUE_WINDOW_IDLE";
//             }
//         }
        
//         // Exactly one day after the 21-day cycle expires
//         if (dueReminder > 0 && todayTime === cycleEndDate.getTime() + 86400000) {
//             return "CLOSED";
//         }
//     }
//     return null;
// }

// // ═════════════════════════════════════════════════════════════
// // 2. SCANNER — runs every 5 min via recurring trigger
// // ═════════════════════════════════════════════════════════════

// function checkAndQueueReminders() {
//     const sheet = findSheet("schedule contacts");
//     if (!sheet) { _log("Schedule Contacts sheet not found."); return; }

//     _ensureHeaders(sheet);

//     const lastRow = sheet.getLastRow();
//     if (lastRow < 2) { Logger.log("No data rows in Schedule Contacts sheet."); return; }

//     const col = _buildColMap(sheet);
//     const queueColIdx = col["Queue"];
//     if (queueColIdx === undefined) { _log("Queue column not found in Schedule Contacts."); return; }

//     // AM/PM Sending Window (e.g. 9:00 AM to 7:59 PM)
//     const tz = Session.getScriptTimeZone();
//     const currentHour = parseInt(Utilities.formatDate(new Date(), tz, "H"), 10);
//     const isWithinTimeWindow = (currentHour >= 9 && currentHour < 20);

//     // Guard: skip if Queue column still has live processing ranks
//     const qColVals = sheet.getRange(2, queueColIdx + 1, lastRow - 1, 1).getValues();
//     const alreadyActive = qColVals.some(r => r[0] !== "" && r[0] !== null && Number(r[0]) > 0);
    
//     if (alreadyActive) {
//         if (isWithinTimeWindow) {
//             // High-volume continuity logic: Re-ignite dead triggers so bulk cycles don't get stuck tomorrow
//             const hasTrigger = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === "dispatchNextReminder");
//             if (!hasTrigger) {
//                 Logger.log("✅ Queue active but internal dispatch died/paused. Auto-resuming to prevent blocks.");
//                 _nextDispatch();
//             }
//         } else {
//             Logger.log("Queue active, but currently outside AM/PM sending window. Sleeping until 9 AM.");
//         }
//         return;
//     }

//     if (!isWithinTimeWindow) {
//         Logger.log("Outside allowed sending window (9 AM - 8 PM). Not scanning new inputs.");
//         return;
//     }

//     const todayStr = Utilities.formatDate(new Date(), tz, "dd-MM-yyyy");

//     const configSheet = findSheet("config");
//     const globalPayBuf = configSheet ? (parseInt(configSheet.getRange("B5").getValue(), 10) || 0) : 0;
//     const globalDueBuf = configSheet ? (parseInt(configSheet.getRange("B6").getValue(), 10) || 0) : 0;
//     const globalRepeatDue = configSheet ? (parseInt(configSheet.getRange("B7").getValue(), 10) || 0) : 0;

//     const totalCols = Math.max(sheet.getLastColumn(), SC_HEADERS.length);
//     const data = sheet.getRange(1, 1, lastRow, totalCols).getValues();

//     const eligible = [];

//     for (let r = 1; r < data.length; r++) {
//         const row = data[r];
//         if (row.every(c => c === "" || c === null || c === undefined)) continue;

//         if (row[col["Enable"]] !== true) continue;

//         const userId = String(row[col["User ID"]] || "").trim();
//         const userName = String(row[col["User Name"]] || "").trim();
//         const rawPhone = String(row[col["Cell No"]] || "").trim();
//         const feeStr = String(row[col["Fee"]] || "").trim();
//         const payDay = parseInt(row[col["Pay Date"]], 10);
        
//         // Strictly sanitize number representations
//         const cleanFee = feeStr.replace(/[^0-9.-]+/g, "");
//         const feeNum = parseFloat(cleanFee);

//         const postStatus = String(row[col["Post Reminder Status"]] || "").trim();
//         const postTimestamp = _readTimestamp(row[col["Post Reminder Timestamp"]], tz);
//         const preTimestamp = _readTimestamp(row[col["Pre Reminder Timestamp"]], tz);

//         if (!rawPhone || isNaN(payDay)) continue;
//         const phone = _normPhone(rawPhone);
//         if (!phone) {
//             _log("Invalid phone '" + rawPhone + "' | User ID: " + userId);
//             continue;
//         }

//         const msgType = _checkCycle(payDay, globalPayBuf, globalDueBuf, globalRepeatDue);

//         // Stop Condition A: Fee 0 marked paid
//         if (msgType === "DUE_REMINDER" || msgType === "DUE_WINDOW_IDLE") {
//             if (isNaN(feeNum) || feeNum <= 0) {
//                 if (postStatus !== "Paid") {
//                     _writePostResult(r + 1, col, "Paid", null);
//                     Logger.log("Row " + (r + 1) + " | " + userName + ": Fee is 0 inside cycle → Status recorded as Paid");
//                 }
//                 continue;
//             }
//         }

//         // Stop Condition B: Recurrence Cycle Elapsed (Exceeded 21 Days)
//         if (msgType === "CLOSED") {
//             if (postStatus !== "Closed" && postStatus !== "Paid") {
//                 _writePostResult(r + 1, col, "Closed", null);
//                 Logger.log("Row " + (r + 1) + " | " + userName + ": Cycle exceeded limit of 21 days → Status recorded as Closed");
//             }
//             continue;
//         }

//         if (msgType === "PAY_REMINDER") {
//             if (isNaN(feeNum) || feeNum <= 0) continue;
//             if (preTimestamp.startsWith(todayStr)) continue;
            
//             // Priority 2 = fresh message sequence
//             eligible.push({ sheetRow: r + 1, type: "PAY_REMINDER", priority: 2, userId: userId });
//             Logger.log("  → ✅ QUEUED [PAY_REMINDER]");
            
//         } else if (msgType === "DUE_REMINDER") {
//             if (postTimestamp.startsWith(todayStr)) continue;
            
//             // Priority 1 = give priority those contacts already sent messages (DUE recurrent messages sort first)
//             eligible.push({ sheetRow: r + 1, type: "DUE_REMINDER", priority: 1, userId: userId });
//             Logger.log("  → ✅ QUEUED [DUE_REMINDER]");
//         }
//     }

//     if (eligible.length === 0) {
//         Logger.log("No reminders pending due limits at this exact cycle day.");
//         return;
//     }

//     // Sort by priority logic (Recurrent due messages get scheduled to dispatch first)
//     eligible.sort((a, b) => a.priority - b.priority);

//     for (let i = 0; i < eligible.length; i++) {
//         sheet.getRange(eligible[i].sheetRow, queueColIdx + 1).setValue(i + 1);
//         Logger.log("Queue rank " + (i + 1) + " assigned → row " + eligible[i].sheetRow + " (" + eligible[i].type + ")");
//     }

//     Logger.log("✅ Queue structure validated — " + eligible.length + " contact(s). Enacting first secure dispatch.");
//     _nextDispatch();
// }

// // ═════════════════════════════════════════════════════════════
// // 3. DISPATCHER — fired by random-delay triggers
// // ═════════════════════════════════════════════════════════════

// function dispatchNextReminder() {
//     const tz = Session.getScriptTimeZone();
//     const currentHour = parseInt(Utilities.formatDate(new Date(), tz, "H"), 10);
    
//     // Halt dispatch immediately if crossing nightly AM/PM threshold window
//     if (currentHour < 9 || currentHour >= 20) {
//         Logger.log("Dispatcher strictly halted: Left allowable AM/PM timeframe (9 AM - 8 PM). Re-initiation programmed for 9 AM tomorrow.");
//         return;
//     }

//     const sheet = findSheet("schedule contacts");
//     if (!sheet) { _log("Schedule Contacts sheet not found in dispatcher."); return; }

//     const lastRow = sheet.getLastRow();
//     if (lastRow < 2) return;

//     const col = _buildColMap(sheet);
//     const queueColIdx = col["Queue"];
//     if (queueColIdx === undefined) return;
//     const queueCol1 = queueColIdx + 1; 
//     const idCol1 = col["User ID"] + 1;

//     const totalCols = Math.max(sheet.getLastColumn(), SC_HEADERS.length);
//     const data = sheet.getRange(2, 1, lastRow - 1, totalCols).getValues();

//     // Look for rank 1
//     let targetIdx = -1;
//     for (let i = 0; i < data.length; i++) {
//         if (parseInt(data[i][queueColIdx], 10) === 1) { targetIdx = i; break; }
//     }

//     if (targetIdx === -1) {
//         Logger.log("Dispatcher evaluated: Internal target queue is blank.");
//         return;
//     }

//     const row = data[targetIdx];
//     const sheetRow = targetIdx + 2; 

//     const userId = String(row[col["User ID"]] || "").trim();
//     const userName = String(row[col["User Name"]] || "").trim();
//     const rawPhone = String(row[col["Cell No"]] || "").trim();
//     const feeStr = String(row[col["Fee"]] || "").trim();
//     const payDay = parseInt(row[col["Pay Date"]], 10);
//     const pkg = String(row[col["Package"]] || "").trim();
    
//     // Strict parsing ensures commas evaluate fully rather than truncating
//     const cleanFee = feeStr.replace(/[^0-9.-]+/g, "");
//     const feeNum = parseFloat(cleanFee);

//     const phone = _normPhone(rawPhone);
//     if (!phone) {
//         Logger.log("❌ Dispatcher: invalid or corrupted phone string → row " + sheetRow);
//         _log("Invalid phone string '" + rawPhone + "' skips execution block at dispatch.");
//         const remaining = _shiftReminderQueue(sheet, userId, queueCol1, idCol1);
//         if (remaining > 0) _nextDispatch();
//         return;
//     }

//     const configSheet = findSheet("config");
//     const globalPayBuf = configSheet ? (parseInt(configSheet.getRange("B5").getValue(), 10) || 0) : 0;
//     const globalDueBuf = configSheet ? (parseInt(configSheet.getRange("B6").getValue(), 10) || 0) : 0;
//     const globalRepeatDue = configSheet ? (parseInt(configSheet.getRange("B7").getValue(), 10) || 0) : 0;

//     const msgType = _checkCycle(payDay, globalPayBuf, globalDueBuf, globalRepeatDue);

//     if (msgType !== "PAY_REMINDER" && msgType !== "DUE_REMINDER") {
//         Logger.log("❌ Dispatcher: Sequence mismatch. Message expired or handled externally → row " + sheetRow);
//         const remaining = _shiftReminderQueue(sheet, userId, queueCol1, idCol1);
//         if (remaining > 0) _nextDispatch();
//         return;
//     }

//     if (msgType === "PAY_REMINDER" && (isNaN(feeNum) || feeNum <= 0)) {
//         const remaining = _shiftReminderQueue(sheet, userId, queueCol1, idCol1);
//         if (remaining > 0) _nextDispatch();
//         return;
//     }

//     const template = getMessageTemplate(msgType);
//     const timestamp = Utilities.formatDate(new Date(), tz, "dd-MM-yyyy HH:mm:ss");

//     if (!template) {
//         _log("Template empty. Cannot fulfill send intent for " + userName);
//         if (msgType === "PAY_REMINDER") _writePreResult(sheetRow, col, "Failed — template empty", timestamp);
//         else _writePostResult(sheetRow, col, "Failed — template empty", timestamp);
        
//         const remaining = _shiftReminderQueue(sheet, userId, queueCol1, idCol1);
//         if (remaining > 0) _nextDispatch();
//         return;
//     }

//     const payDateLabel = payDay + " " + Utilities.formatDate(new Date(), tz, "MMMM yyyy");
//     const message = template
//         .replace(/\{User Name\}/gi, userName)
//         .replace(/\{User ID\}/gi, userId)
//         .replace(/\{Package\}/gi, pkg)
//         .replace(/\{Fee\}/gi, feeStr)
//         .replace(/\{Pay Date\}/gi, payDateLabel);

//     Logger.log("Initiating target loop → " + userName + " | row " + sheetRow + " | Sequence: " + msgType);

//     const result = sendWhatsAppMessage(phone, message);

//     if (result.success) {
//         if (msgType === "PAY_REMINDER") _writePreResult(sheetRow, col, "Sent", timestamp);
//         else _writePostResult(sheetRow, col, "Sent", timestamp);
//         Logger.log("✅ Message safely passed to endpoint.");
//     } else {
//         if (msgType === "PAY_REMINDER") _writePreResult(sheetRow, col, "Failed", timestamp);
//         else _writePostResult(sheetRow, col, "Failed", timestamp);
//         Logger.log("❌ Service failed internal response boundary.");
//         _log("Connection failure returning upstream | " + userName + " | Error: " + result.error);
//     }

//     // Shift ID matching rather than precise row index calculation preventing ordering issues
//     const remaining = _shiftReminderQueue(sheet, userId, queueCol1, idCol1);
//     if (remaining > 0) {
//         _nextDispatch();
//     } else {
//         Logger.log("✅ The active queued memory chunk has been finalized completely.");
//     }
// }

// // ═════════════════════════════════════════════════════════════
// // 4. QUEUE SHIFT HELPER  
// // ═════════════════════════════════════════════════════════════

// function _shiftReminderQueue(sheet, sentUserId, queueCol1, idCol1) {
//     const lastRow = sheet.getLastRow();
//     if (lastRow < 2) return 0;

//     const rangeQ = sheet.getRange(2, queueCol1, lastRow - 1, 1);
//     const rangeID = sheet.getRange(2, idCol1, lastRow - 1, 1);
//     const valsQ = rangeQ.getValues();
//     const valsID = rangeID.getValues();
//     let remaining = 0;
    
//     // Safeguard array references against empty cell bounds
//     const sentIdNormalize = String(sentUserId).trim();

//     for (let i = 0; i < valsQ.length; i++) {
//         const rowUserId = String(valsID[i][0] || "").trim();
//         const q = parseInt(valsQ[i][0], 10);

//         // Wipe position if we explicitly match ID
//         if (rowUserId === sentIdNormalize && sentIdNormalize !== "") {
//             valsQ[i][0] = ""; 
//         } else if (!isNaN(q) && q > 0) {
//             // Shift unfulfilled blocks one spot lower uniformly
//             const newPos = q - 1;
//             valsQ[i][0] = newPos > 0 ? newPos : "";
//             if (newPos > 0) remaining++;
//         }
//     }

//     rangeQ.setValues(valsQ);
//     return remaining;
// }

// // ═════════════════════════════════════════════════════════════
// // 5. TRIGGER MANAGEMENT + RANDOM UNIQUE DELAYS
// // ═════════════════════════════════════════════════════════════

// function installTrigger() {
//     const fn = "checkAndQueueReminders";
//     ScriptApp.getProjectTriggers().forEach(t => {
//         if (t.getHandlerFunction() === fn) ScriptApp.deleteTrigger(t);
//     });
//     ScriptApp.newTrigger(fn).timeBased().everyMinutes(5).create();
//     SpreadsheetApp.getUi().alert(
//         "✅ Trigger Loop Enacted",
//         "The system activates checks automatically.\n" +
//         "Messages explicitly limited spanning 9:00 AM to 8:00 PM to circumvent blocking.\n" +
//         "Random intervals established uniformly spanning 30s to 180s.\n\n" +
//         "Keep tabs on the Queue column for live outputs.",
//         SpreadsheetApp.getUi().ButtonSet.OK
//     );
// }

// function removeTriggers() {
//     const fns = ["checkAndQueueReminders", "dispatchNextReminder"];
//     let n = 0;
//     ScriptApp.getProjectTriggers().forEach(t => {
//         if (fns.includes(t.getHandlerFunction())) { ScriptApp.deleteTrigger(t); n++; }
//     });
//     SpreadsheetApp.getUi().alert("🗑️ Removed " + n + " reminder trigger(s).");
// }

// function _nextDispatch() {
//     ScriptApp.getProjectTriggers().forEach(t => {
//         if (t.getHandlerFunction() === "dispatchNextReminder") ScriptApp.deleteTrigger(t);
//     });
    
//     // Implementation: Ensure a unique pattern avoiding exact timestamps: Random bounded strictly between 30 and 180 sec.
//     const sec = Math.floor(Math.random() * (180 - 30 + 1)) + 30;
    
//     ScriptApp.newTrigger("dispatchNextReminder").timeBased().after(sec * 1000).create();
//     Logger.log("⏱️ Future target event sequenced automatically globally in ~" + sec + "s");
// }

// // ═════════════════════════════════════════════════════════════
// // 6. WRITERS AND UTILITY CONTROLLERS
// // ═════════════════════════════════════════════════════════════

// function _ensureHeaders(sheet) {
//     const totalCols = Math.max(sheet.getLastColumn(), SC_HEADERS.length);
//     const headers = sheet.getRange(1, 1, 1, totalCols).getValues()[0];
//     SC_HEADERS.forEach((name, i) => {
//         if (String(headers[i] || "").trim() !== name) {
//             sheet.getRange(1, i + 1).setValue(name).setFontWeight("bold");
//         }
//     });
// }

// function _writePostResult(rowIndex, col, status, timestamp) {
//     try {
//         const sheet = findSheet("schedule contacts");
//         if (!sheet) return;
//         const statusIdx = col["Post Reminder Status"];
//         const tsIdx = col["Post Reminder Timestamp"];
//         if (statusIdx !== undefined)
//             sheet.getRange(rowIndex, statusIdx + 1).setValue(status);
//         if (tsIdx !== undefined && timestamp) {
//             const tsRange = sheet.getRange(rowIndex, tsIdx + 1);
//             tsRange.setNumberFormat("@");  
//             tsRange.setValue(timestamp);
//         }
//     } catch (e) {
//         Logger.log("❌ Post result generic fault row " + rowIndex + ": " + e.message);
//     }
// }

// function _writePreResult(rowIndex, col, status, timestamp) {
//     try {
//         const sheet = findSheet("schedule contacts");
//         if (!sheet) return;
//         const statusIdx = col["Pre Reminder Status"];
//         const tsIdx = col["Pre Reminder Timestamp"];
//         if (statusIdx !== undefined)
//             sheet.getRange(rowIndex, statusIdx + 1).setValue(status);
//         if (tsIdx !== undefined && timestamp) {
//             const tsRange = sheet.getRange(rowIndex, tsIdx + 1);
//             tsRange.setNumberFormat("@"); 
//             tsRange.setValue(timestamp);
//         }
//     } catch (e) {
//         Logger.log("❌ Pre result generic fault row " + rowIndex + ": " + e.message);
//     }
// }

// function _log(message) {
//     const ss = SpreadsheetApp.getActiveSpreadsheet();
//     let log = findSheet("logs");
//     if (!log) {
//         log = ss.insertSheet("Logs");
//         log.getRange(1, 1, 1, 3)
//             .setValues([["Timestamp", "Error Message", "Details"]])
//             .setFontWeight("bold");
//     }
//     log.appendRow([new Date(), message, ""]);
// }

// function runNow() {
//     Logger.log("══ Manual runNow() Invocation Endpoint ══");
//     checkAndQueueReminders();
// }


// /**
//  * ════════════════════════════════════════════════════════════════════════════
//  * 3_Orchestration.gs - Reminder Engine + Random-Delay Trigger Chain
//  * ════════════════════════════════════════════════════════════════════════════
//  *
//  * SCHEDULE CONTACTS SHEET COLUMNS (A–L)
//  * ─────────────────────────────────────────────────────────────────────────
//  *   A  Enable
//  *   B  User ID
//  *   C  User Name
//  *   D  Cell No
//  *   E  Fee
//  *   F  Pay Date
//  *   G  Package
//  *   H  Queue                   ← live queue position (1=next … blank=idle)
//  *   I  Pre Reminder Status     ← "Sent" / "Failed"
//  *   J  Pre Reminder Timestamp  ← "dd-MM-yyyy HH:mm:ss"
//  *   K  Post Reminder Status    ← "Sent" / "Failed" / "Paid" / "Closed"
//  *   L  Post Reminder Timestamp ← "dd-MM-yyyy HH:mm:ss"
//  */

// const SC_HEADERS = [
//     "Enable",                   // A
//     "User ID",                  // B
//     "User Name",                // C
//     "Cell No",                  // D
//     "Fee",                      // E
//     "Pay Date",                 // F
//     "Package",                  // G
//     "Queue",                    // H
//     "Pre Reminder Status",      // I
//     "Pre Reminder Timestamp",   // J
//     "Post Reminder Status",     // K
//     "Post Reminder Timestamp"   // L
// ];

// // ═════════════════════════════════════════════════════════════
// // 1. CYCLE HELPER
// // ═════════════════════════════════════════════════════════════

// function _checkCycle(payDayNum, payDateReminder, dueReminder, repeatDue) {
//     const today = new Date();
//     today.setHours(0,0,0,0);
//     const todayTime = today.getTime();
    
//     // Evaluate across adjacent months to catch boundaries safely
//     let candidates = [
//         new Date(today.getFullYear(), today.getMonth() - 1, payDayNum, 0,0,0,0),
//         new Date(today.getFullYear(), today.getMonth(), payDayNum, 0,0,0,0),
//         new Date(today.getFullYear(), today.getMonth() + 1, payDayNum, 0,0,0,0)
//     ];
    
//     for (const cPayDate of candidates) {
//         let preDate = new Date(cPayDate.getTime());
//         preDate.setDate(preDate.getDate() - payDateReminder);
        
//         let firstPostDate = new Date(cPayDate.getTime());
//         firstPostDate.setDate(firstPostDate.getDate() + dueReminder);
        
//         let cycleEndDate = new Date(firstPostDate.getTime());
//         cycleEndDate.setDate(cycleEndDate.getDate() + 21); // Strictly 21 day recurrent cycle
        
//         if (payDateReminder > 0 && todayTime === preDate.getTime()) {
//             return "PAY_REMINDER";
//         }
        
//         if (dueReminder > 0 && todayTime >= firstPostDate.getTime() && todayTime <= cycleEndDate.getTime()) {
//             let daysDiff = Math.floor((todayTime - firstPostDate.getTime()) / 86400000);
//             if (daysDiff === 0) {
//                 return "DUE_REMINDER_FIRST";
//             } else if (repeatDue > 0 && daysDiff % repeatDue === 0) {
//                 return "DUE_REMINDER_REPEAT";
//             } else {
//                 return "DUE_WINDOW_IDLE";
//             }
//         }
        
//         // Exactly one day after the 21-day cycle expires
//         if (dueReminder > 0 && todayTime === cycleEndDate.getTime() + 86400000) {
//             return "CLOSED";
//         }
//     }
//     return null;
// }

// // ═════════════════════════════════════════════════════════════
// // 2. SCANNER — runs every 5 min via recurring trigger
// // ═════════════════════════════════════════════════════════════

// function checkAndQueueReminders() {
//     const sheet = findSheet("schedule contacts");
//     if (!sheet) { _log("Schedule Contacts sheet not found."); return; }

//     _ensureHeaders(sheet);

//     const lastRow = sheet.getLastRow();
//     if (lastRow < 2) { Logger.log("No data rows in Schedule Contacts sheet."); return; }

//     const col = _buildColMap(sheet);
//     const queueColIdx = col["Queue"];
//     if (queueColIdx === undefined) { _log("Queue column not found in Schedule Contacts."); return; }

//     // AM/PM Sending Window (e.g. 9:00 AM to 7:59 PM)
//     const tz = Session.getScriptTimeZone();
//     const currentHour = parseInt(Utilities.formatDate(new Date(), tz, "H"), 10);
//     const isWithinTimeWindow = (currentHour >= 9 && currentHour < 20);

//     // Guard: skip if Queue column still has live processing ranks
//     const qColVals = sheet.getRange(2, queueColIdx + 1, lastRow - 1, 1).getValues();
//     const alreadyActive = qColVals.some(r => r[0] !== "" && r[0] !== null && Number(r[0]) > 0);
    
//     if (alreadyActive) {
//         if (isWithinTimeWindow) {
//             // High-volume continuity logic: Re-ignite dead triggers so bulk cycles don't get stuck tomorrow
//             const hasTrigger = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === "dispatchNextReminder");
//             if (!hasTrigger) {
//                 Logger.log("✅ Queue active but internal dispatch died/paused. Auto-resuming to prevent blocks.");
//                 _nextDispatch();
//             }
//         } else {
//             Logger.log("Queue active, but currently outside AM/PM sending window. Sleeping until 9 AM.");
//         }
//         return;
//     }

//     if (!isWithinTimeWindow) {
//         Logger.log("Outside allowed sending window (9 AM - 8 PM). Not scanning new inputs.");
//         return;
//     }

//     const todayStr = Utilities.formatDate(new Date(), tz, "dd-MM-yyyy");

//     const configSheet = findSheet("config");
//     const globalPayBuf = configSheet ? (parseInt(configSheet.getRange("B5").getValue(), 10) || 0) : 0;
//     const globalDueBuf = configSheet ? (parseInt(configSheet.getRange("B6").getValue(), 10) || 0) : 0;
//     const globalRepeatDue = configSheet ? (parseInt(configSheet.getRange("B7").getValue(), 10) || 0) : 0;

//     const totalCols = Math.max(sheet.getLastColumn(), SC_HEADERS.length);
//     const data = sheet.getRange(1, 1, lastRow, totalCols).getValues();

//     const eligible = [];

//     for (let r = 1; r < data.length; r++) {
//         const row = data[r];
//         if (row.every(c => c === "" || c === null || c === undefined)) continue;

//         if (row[col["Enable"]] !== true) continue;

//         const userId = String(row[col["User ID"]] || "").trim();
//         const userName = String(row[col["User Name"]] || "").trim();
//         const rawPhone = String(row[col["Cell No"]] || "").trim();
//         const feeStr = String(row[col["Fee"]] || "").trim();
//         const payDay = parseInt(row[col["Pay Date"]], 10);
        
//         // Strictly sanitize number representations
//         const cleanFee = feeStr.replace(/[^0-9.-]+/g, "");
//         const feeNum = parseFloat(cleanFee);

//         const postStatus = String(row[col["Post Reminder Status"]] || "").trim();
//         const postTimestamp = _readTimestamp(row[col["Post Reminder Timestamp"]], tz);
//         const preTimestamp = _readTimestamp(row[col["Pre Reminder Timestamp"]], tz);

//         if (!rawPhone || isNaN(payDay)) continue;
//         const phone = _normPhone(rawPhone);
//         if (!phone) {
//             _log("Invalid phone '" + rawPhone + "' | User ID: " + userId);
//             continue;
//         }

//         const msgType = _checkCycle(payDay, globalPayBuf, globalDueBuf, globalRepeatDue);

//         // Stop Condition A: Fee 0 marked paid
//         if (msgType === "DUE_REMINDER_FIRST" || msgType === "DUE_REMINDER_REPEAT" || msgType === "DUE_WINDOW_IDLE") {
//             if (isNaN(feeNum) || feeNum <= 0) {
//                 if (postStatus !== "Paid") {
//                     _writePostResult(r + 1, col, "Paid", null);
//                     Logger.log("Row " + (r + 1) + " | " + userName + ": Fee is 0 inside cycle → Status recorded as Paid");
//                 }
//                 continue;
//             }
//         }

//         // Stop Condition B: Recurrence Cycle Elapsed (Exceeded 21 Days)
//         if (msgType === "CLOSED") {
//             if (postStatus !== "Closed" && postStatus !== "Paid") {
//                 _writePostResult(r + 1, col, "Closed", null);
//                 Logger.log("Row " + (r + 1) + " | " + userName + ": Cycle exceeded limit of 21 days → Status recorded as Closed");
//             }
//             continue;
//         }

//         if (msgType === "PAY_REMINDER") {
//             if (isNaN(feeNum) || feeNum <= 0) continue;
//             if (preTimestamp.startsWith(todayStr)) continue;
            
//             // Priority 1 = fresh message sequence (Pre)
//             eligible.push({ sheetRow: r + 1, type: "PAY_REMINDER", priority: 1, userId: userId });
//             Logger.log("  → ✅ QUEUED [PAY_REMINDER]");
            
//         } else if (msgType === "DUE_REMINDER_FIRST") {
//             if (postTimestamp.startsWith(todayStr)) continue;
            
//             // Priority 1 = fresh message sequence (First Post)
//             eligible.push({ sheetRow: r + 1, type: "DUE_REMINDER_FIRST", priority: 1, userId: userId });
//             Logger.log("  → ✅ QUEUED [DUE_REMINDER_FIRST]");

//         } else if (msgType === "DUE_REMINDER_REPEAT") {
//             if (postTimestamp.startsWith(todayStr)) continue;
            
//             // Priority 2 = repeated message (put backwards in queue safely)
//             eligible.push({ sheetRow: r + 1, type: "DUE_REMINDER_REPEAT", priority: 2, userId: userId });
//             Logger.log("  → ✅ QUEUED [DUE_REMINDER_REPEAT]");
//         }
//     }

//     if (eligible.length === 0) {
//         Logger.log("No reminders pending due limits at this exact cycle day.");
//         return;
//     }

//     // Sort by priority logic (Recurrent due messages get scheduled to dispatch first)
//     eligible.sort((a, b) => a.priority - b.priority);

//     for (let i = 0; i < eligible.length; i++) {
//         sheet.getRange(eligible[i].sheetRow, queueColIdx + 1).setValue(i + 1);
//         Logger.log("Queue rank " + (i + 1) + " assigned → row " + eligible[i].sheetRow + " (" + eligible[i].type + ")");
//     }

//     Logger.log("✅ Queue structure validated — " + eligible.length + " contact(s). Enacting first secure dispatch.");
//     _nextDispatch();
// }

// // ═════════════════════════════════════════════════════════════
// // 3. DISPATCHER — fired by random-delay triggers
// // ═════════════════════════════════════════════════════════════

// function dispatchNextReminder() {
//     const tz = Session.getScriptTimeZone();
//     const currentHour = parseInt(Utilities.formatDate(new Date(), tz, "H"), 10);
    
//     // Halt dispatch immediately if crossing nightly AM/PM threshold window
//     if (currentHour < 9 || currentHour >= 20) {
//         Logger.log("Dispatcher strictly halted: Left allowable AM/PM timeframe (9 AM - 8 PM). Re-initiation programmed for 9 AM tomorrow.");
//         return;
//     }

//     const sheet = findSheet("schedule contacts");
//     if (!sheet) { _log("Schedule Contacts sheet not found in dispatcher."); return; }

//     const lastRow = sheet.getLastRow();
//     if (lastRow < 2) return;

//     const col = _buildColMap(sheet);
//     const queueColIdx = col["Queue"];
//     if (queueColIdx === undefined) return;
//     const queueCol1 = queueColIdx + 1; 
//     const idCol1 = col["User ID"] + 1;

//     const totalCols = Math.max(sheet.getLastColumn(), SC_HEADERS.length);
//     const data = sheet.getRange(2, 1, lastRow - 1, totalCols).getValues();

//     // Look for rank 1
//     let targetIdx = -1;
//     for (let i = 0; i < data.length; i++) {
//         if (parseInt(data[i][queueColIdx], 10) === 1) { targetIdx = i; break; }
//     }

//     if (targetIdx === -1) {
//         Logger.log("Dispatcher evaluated: Internal target queue is blank.");
//         return;
//     }

//     const row = data[targetIdx];
//     const sheetRow = targetIdx + 2; 

//     const userId = String(row[col["User ID"]] || "").trim();
//     const userName = String(row[col["User Name"]] || "").trim();
//     const rawPhone = String(row[col["Cell No"]] || "").trim();
//     const feeStr = String(row[col["Fee"]] || "").trim();
//     const payDay = parseInt(row[col["Pay Date"]], 10);
//     const pkg = String(row[col["Package"]] || "").trim();
    
//     // Strict parsing ensures commas evaluate fully rather than truncating
//     const cleanFee = feeStr.replace(/[^0-9.-]+/g, "");
//     const feeNum = parseFloat(cleanFee);

//     const phone = _normPhone(rawPhone);
//     if (!phone) {
//         Logger.log("❌ Dispatcher: invalid or corrupted phone string → row " + sheetRow);
//         _log("Invalid phone string '" + rawPhone + "' skips execution block at dispatch.");
//         const remaining = _shiftReminderQueue(sheet, userId, queueCol1, idCol1);
//         if (remaining > 0) _nextDispatch();
//         return;
//     }

//     const configSheet = findSheet("config");
//     const globalPayBuf = configSheet ? (parseInt(configSheet.getRange("B5").getValue(), 10) || 0) : 0;
//     const globalDueBuf = configSheet ? (parseInt(configSheet.getRange("B6").getValue(), 10) || 0) : 0;
//     const globalRepeatDue = configSheet ? (parseInt(configSheet.getRange("B7").getValue(), 10) || 0) : 0;

//     const msgType = _checkCycle(payDay, globalPayBuf, globalDueBuf, globalRepeatDue);

//     if (msgType !== "PAY_REMINDER" && msgType !== "DUE_REMINDER_FIRST" && msgType !== "DUE_REMINDER_REPEAT") {
//         Logger.log("❌ Dispatcher: Sequence mismatch. Message expired or handled externally → row " + sheetRow);
//         const remaining = _shiftReminderQueue(sheet, userId, queueCol1, idCol1);
//         if (remaining > 0) _nextDispatch();
//         return;
//     }

//     if (msgType === "PAY_REMINDER" && (isNaN(feeNum) || feeNum <= 0)) {
//         const remaining = _shiftReminderQueue(sheet, userId, queueCol1, idCol1);
//         if (remaining > 0) _nextDispatch();
//         return;
//     }

//     const templateType = (msgType === "DUE_REMINDER_FIRST" || msgType === "DUE_REMINDER_REPEAT") ? "DUE_REMINDER" : msgType;
//     const template = getMessageTemplate(templateType);
//     const timestamp = Utilities.formatDate(new Date(), tz, "dd-MM-yyyy HH:mm:ss");

//     if (!template) {
//         _log("Template empty. Cannot fulfill send intent for " + userName);
//         if (msgType === "PAY_REMINDER") _writePreResult(sheetRow, col, "Failed — template empty", timestamp);
//         else _writePostResult(sheetRow, col, "Failed — template empty", timestamp);
        
//         const remaining = _shiftReminderQueue(sheet, userId, queueCol1, idCol1);
//         if (remaining > 0) _nextDispatch();
//         return;
//     }

//     const payDateLabel = payDay + " " + Utilities.formatDate(new Date(), tz, "MMMM yyyy");
//     const message = template
//         .replace(/\{User Name\}/gi, userName)
//         .replace(/\{User ID\}/gi, userId)
//         .replace(/\{Package\}/gi, pkg)
//         .replace(/\{Fee\}/gi, feeStr)
//         .replace(/\{Pay Date\}/gi, payDateLabel);

//     Logger.log("Initiating target loop → " + userName + " | row " + sheetRow + " | Sequence: " + msgType);

//     const result = sendWhatsAppMessage(phone, message);

//     if (result.success) {
//         if (msgType === "PAY_REMINDER") _writePreResult(sheetRow, col, "Sent", timestamp);
//         else _writePostResult(sheetRow, col, "Sent", timestamp);
//         Logger.log("✅ Message safely passed to endpoint.");
//     } else {
//         if (msgType === "PAY_REMINDER") _writePreResult(sheetRow, col, "Failed", timestamp);
//         else _writePostResult(sheetRow, col, "Failed", timestamp);
//         Logger.log("❌ Service failed internal response boundary.");
//         _log("Connection failure returning upstream | " + userName + " | Error: " + result.error);
//     }

//     // Shift ID matching rather than precise row index calculation preventing ordering issues
//     const remaining = _shiftReminderQueue(sheet, userId, queueCol1, idCol1);
//     if (remaining > 0) {
//         _nextDispatch();
//     } else {
//         Logger.log("✅ The active queued memory chunk has been finalized completely.");
//     }
// }

// // ═════════════════════════════════════════════════════════════
// // 4. QUEUE SHIFT HELPER  
// // ═════════════════════════════════════════════════════════════

// function _shiftReminderQueue(sheet, sentUserId, queueCol1, idCol1) {
//     const lastRow = sheet.getLastRow();
//     if (lastRow < 2) return 0;

//     const rangeQ = sheet.getRange(2, queueCol1, lastRow - 1, 1);
//     const rangeID = sheet.getRange(2, idCol1, lastRow - 1, 1);
//     const valsQ = rangeQ.getValues();
//     const valsID = rangeID.getValues();
//     let remaining = 0;
    
//     // Safeguard array references against empty cell bounds
//     const sentIdNormalize = String(sentUserId).trim();

//     for (let i = 0; i < valsQ.length; i++) {
//         const rowUserId = String(valsID[i][0] || "").trim();
//         const q = parseInt(valsQ[i][0], 10);

//         // Wipe position if we explicitly match ID
//         if (rowUserId === sentIdNormalize && sentIdNormalize !== "") {
//             valsQ[i][0] = ""; 
//         } else if (!isNaN(q) && q > 0) {
//             // Shift unfulfilled blocks one spot lower uniformly
//             const newPos = q - 1;
//             valsQ[i][0] = newPos > 0 ? newPos : "";
//             if (newPos > 0) remaining++;
//         }
//     }

//     rangeQ.setValues(valsQ);
//     return remaining;
// }

// // ═════════════════════════════════════════════════════════════
// // 5. TRIGGER MANAGEMENT + RANDOM UNIQUE DELAYS
// // ═════════════════════════════════════════════════════════════

// function installTrigger() {
//     const fn = "checkAndQueueReminders";
//     ScriptApp.getProjectTriggers().forEach(t => {
//         if (t.getHandlerFunction() === fn) ScriptApp.deleteTrigger(t);
//     });
//     ScriptApp.newTrigger(fn).timeBased().everyMinutes(5).create();
//     SpreadsheetApp.getUi().alert(
//         "✅ Trigger Loop Enacted",
//         "The system activates checks automatically.\n" +
//         "Messages explicitly limited spanning 9:00 AM to 8:00 PM to circumvent blocking.\n" +
//         "Random intervals established uniformly spanning 30s to 180s.\n\n" +
//         "Keep tabs on the Queue column for live outputs.",
//         SpreadsheetApp.getUi().ButtonSet.OK
//     );
// }

// function removeTriggers() {
//     const fns = ["checkAndQueueReminders", "dispatchNextReminder"];
//     let n = 0;
//     ScriptApp.getProjectTriggers().forEach(t => {
//         if (fns.includes(t.getHandlerFunction())) { ScriptApp.deleteTrigger(t); n++; }
//     });
//     SpreadsheetApp.getUi().alert("🗑️ Removed " + n + " reminder trigger(s).");
// }

// function _nextDispatch() {
//     ScriptApp.getProjectTriggers().forEach(t => {
//         if (t.getHandlerFunction() === "dispatchNextReminder") ScriptApp.deleteTrigger(t);
//     });
    
//     // Implementation: Ensure a unique pattern avoiding exact timestamps: Random bounded strictly between 30 and 180 sec.
//     const sec = Math.floor(Math.random() * (180 - 30 + 1)) + 30;
    
//     ScriptApp.newTrigger("dispatchNextReminder").timeBased().after(sec * 1000).create();
//     Logger.log("⏱️ Future target event sequenced automatically globally in ~" + sec + "s");
// }

// // ═════════════════════════════════════════════════════════════
// // 6. WRITERS AND UTILITY CONTROLLERS
// // ═════════════════════════════════════════════════════════════

// function _ensureHeaders(sheet) {
//     const totalCols = Math.max(sheet.getLastColumn(), SC_HEADERS.length);
//     const headers = sheet.getRange(1, 1, 1, totalCols).getValues()[0];
//     SC_HEADERS.forEach((name, i) => {
//         if (String(headers[i] || "").trim() !== name) {
//             sheet.getRange(1, i + 1).setValue(name).setFontWeight("bold");
//         }
//     });
// }

// function _writePostResult(rowIndex, col, status, timestamp) {
//     try {
//         const sheet = findSheet("schedule contacts");
//         if (!sheet) return;
//         const statusIdx = col["Post Reminder Status"];
//         const tsIdx = col["Post Reminder Timestamp"];
//         if (statusIdx !== undefined)
//             sheet.getRange(rowIndex, statusIdx + 1).setValue(status);
//         if (tsIdx !== undefined && timestamp) {
//             const tsRange = sheet.getRange(rowIndex, tsIdx + 1);
//             tsRange.setNumberFormat("@");  
//             tsRange.setValue(timestamp);
//         }
//     } catch (e) {
//         Logger.log("❌ Post result generic fault row " + rowIndex + ": " + e.message);
//     }
// }

// function _writePreResult(rowIndex, col, status, timestamp) {
//     try {
//         const sheet = findSheet("schedule contacts");
//         if (!sheet) return;
//         const statusIdx = col["Pre Reminder Status"];
//         const tsIdx = col["Pre Reminder Timestamp"];
//         if (statusIdx !== undefined)
//             sheet.getRange(rowIndex, statusIdx + 1).setValue(status);
//         if (tsIdx !== undefined && timestamp) {
//             const tsRange = sheet.getRange(rowIndex, tsIdx + 1);
//             tsRange.setNumberFormat("@"); 
//             tsRange.setValue(timestamp);
//         }
//     } catch (e) {
//         Logger.log("❌ Pre result generic fault row " + rowIndex + ": " + e.message);
//     }
// }

// function _log(message) {
//     const ss = SpreadsheetApp.getActiveSpreadsheet();
//     let log = findSheet("logs");
//     if (!log) {
//         log = ss.insertSheet("Logs");
//         log.getRange(1, 1, 1, 3)
//             .setValues([["Timestamp", "Error Message", "Details"]])
//             .setFontWeight("bold");
//     }
//     log.appendRow([new Date(), message, ""]);
// }

// function runNow() {
//     Logger.log("══ Manual runNow() Invocation Endpoint ══");
//     checkAndQueueReminders();
// }



/**
 * ════════════════════════════════════════════════════════════════════════════
 * 3_Orchestration.gs - Reminder Engine + Random-Delay Trigger Chain
 * ════════════════════════════════════════════════════════════════════════════
 *
 * SCHEDULE CONTACTS SHEET COLUMNS (A–L)
 * ─────────────────────────────────────────────────────────────────────────
 *   A  Enable
 *   B  User ID
 *   C  User Name
 *   D  Cell No
 *   E  Fee
 *   F  Pay Date
 *   G  Package
 *   H  Queue                   ← live queue position (1=next … blank=idle)
 *   I  Pre Reminder Status     ← "Sent" / "Failed"
 *   J  Pre Reminder Timestamp  ← "dd-MM-yyyy HH:mm:ss"
 *   K  Post Reminder Status    ← "Sent" / "Failed" / "Paid" / "Closed"
 *   L  Post Reminder Timestamp ← "dd-MM-yyyy HH:mm:ss"
 */

const SC_HEADERS = [
    "Enable",                   // A
    "User ID",                  // B
    "User Name",                // C
    "Cell No",                  // D
    "Fee",                      // E
    "Pay Date",                 // F
    "Package",                  // G
    "Queue",                    // H
    "Pre Reminder Status",      // I
    "Pre Reminder Timestamp",   // J
    "Post Reminder Status",     // K
    "Post Reminder Timestamp"   // L
];

// ═════════════════════════════════════════════════════════════
// 1. CYCLE HELPER
// ═════════════════════════════════════════════════════════════

function _checkCycle(payDayNum, payDateReminder, dueReminder, repeatDue) {
    const today = new Date();
    today.setHours(0,0,0,0);
    const todayTime = today.getTime();
    
    // Evaluate across adjacent months to catch boundaries safely
    let candidates = [
        new Date(today.getFullYear(), today.getMonth() - 1, payDayNum, 0,0,0,0),
        new Date(today.getFullYear(), today.getMonth(), payDayNum, 0,0,0,0),
        new Date(today.getFullYear(), today.getMonth() + 1, payDayNum, 0,0,0,0)
    ];
    
    for (const cPayDate of candidates) {
        let preDate = new Date(cPayDate.getTime());
        preDate.setDate(preDate.getDate() - payDateReminder);
        
        let firstPostDate = new Date(cPayDate.getTime());
        firstPostDate.setDate(firstPostDate.getDate() + dueReminder);
        
        let cycleEndDate = new Date(firstPostDate.getTime());
        cycleEndDate.setDate(cycleEndDate.getDate() + 21); // Strictly 21 day recurrent cycle
        
        if (payDateReminder > 0 && todayTime === preDate.getTime()) {
            return "PAY_REMINDER";
        }
        
        if (dueReminder > 0 && todayTime >= firstPostDate.getTime() && todayTime <= cycleEndDate.getTime()) {
            let daysDiff = Math.floor((todayTime - firstPostDate.getTime()) / 86400000);
            if (daysDiff === 0) {
                return "DUE_REMINDER_FIRST";
            } else if (repeatDue > 0 && daysDiff % repeatDue === 0) {
                return "DUE_REMINDER_REPEAT";
            } else {
                return "DUE_WINDOW_IDLE";
            }
        }
        
        // Exactly one day after the 21-day cycle expires
        if (dueReminder > 0 && todayTime === cycleEndDate.getTime() + 86400000) {
            return "CLOSED";
        }
    }
    return null;
}

// ═════════════════════════════════════════════════════════════
// 2. SCANNER — runs every 5 min via recurring trigger
// ═════════════════════════════════════════════════════════════

function checkAndQueueReminders() {
    const sheet = findSheet("schedule contacts");
    if (!sheet) { _log("Schedule Contacts sheet not found."); return; }

    _ensureHeaders(sheet);

    const lastRow = sheet.getLastRow();
    if (lastRow < 2) { Logger.log("No data rows in Schedule Contacts sheet."); return; }

    const col = _buildColMap(sheet);
    const queueColIdx = col["Queue"];
    if (queueColIdx === undefined) { _log("Queue column not found in Schedule Contacts."); return; }

    // AM/PM Sending Window (e.g. 9:00 AM to 7:59 PM)
    const tz = Session.getScriptTimeZone();
    const currentHour = parseInt(Utilities.formatDate(new Date(), tz, "H"), 10);
    const isWithinTimeWindow = (currentHour >= 9 && currentHour < 20);

    // Guard: skip if Queue column still has live processing ranks
    const qColVals = sheet.getRange(2, queueColIdx + 1, lastRow - 1, 1).getValues();
    const alreadyActive = qColVals.some(r => r[0] !== "" && r[0] !== null && parseInt(String(r[0]).trim(), 10) > 0);
    
    if (alreadyActive) {
        if (isWithinTimeWindow) {
            // High-volume continuity logic: Re-ignite dead triggers so bulk cycles don't get stuck tomorrow
            const hasTrigger = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === "dispatchNextReminder");
            if (!hasTrigger) {
                Logger.log("✅ Queue active but internal dispatch died/paused. Auto-resuming to prevent blocks.");
                _nextDispatch();
            }
        } else {
            Logger.log("Queue active, but currently outside AM/PM sending window. Sleeping until 9 AM.");
        }
        return;
    }

    if (!isWithinTimeWindow) {
        Logger.log("Outside allowed sending window (9 AM - 8 PM). Not scanning new inputs.");
        return;
    }

    const todayStr = Utilities.formatDate(new Date(), tz, "dd-MM-yyyy");

    const configSheet = findSheet("config");
    const globalPayBuf = configSheet ? (parseInt(configSheet.getRange("B5").getValue(), 10) || 0) : 0;
    const globalDueBuf = configSheet ? (parseInt(configSheet.getRange("B6").getValue(), 10) || 0) : 0;
    const globalRepeatDue = configSheet ? (parseInt(configSheet.getRange("B7").getValue(), 10) || 0) : 0;

    const totalCols = Math.max(sheet.getLastColumn(), SC_HEADERS.length);
    const data = sheet.getRange(1, 1, lastRow, totalCols).getValues();

    const eligible = [];

    for (let r = 1; r < data.length; r++) {
        const row = data[r];
        if (row.every(c => c === "" || c === null || c === undefined)) continue;

        if (row[col["Enable"]] !== true) continue;

        const userId = String(row[col["User ID"]] || "").trim();
        const userName = String(row[col["User Name"]] || "").trim();
        const rawPhone = String(row[col["Cell No"]] || "").trim();
        const feeStr = String(row[col["Fee"]] || "").trim();
        const payDay = parseInt(row[col["Pay Date"]], 10);
        
        // Strictly sanitize number representations
        const cleanFee = feeStr.replace(/[^0-9.-]+/g, "");
        const feeNum = parseFloat(cleanFee);

        const postStatus = String(row[col["Post Reminder Status"]] || "").trim();
        const postTimestamp = _readTimestamp(row[col["Post Reminder Timestamp"]], tz);
        const preTimestamp = _readTimestamp(row[col["Pre Reminder Timestamp"]], tz);

        if (!rawPhone || isNaN(payDay)) continue;
        const phone = _normPhone(rawPhone);
        if (!phone) {
            _log("Invalid phone '" + rawPhone + "' | User ID: " + userId);
            continue;
        }

        const msgType = _checkCycle(payDay, globalPayBuf, globalDueBuf, globalRepeatDue);

        // Stop Condition A: Fee 0 marked paid
        if (msgType === "DUE_REMINDER_FIRST" || msgType === "DUE_REMINDER_REPEAT" || msgType === "DUE_WINDOW_IDLE") {
            if (isNaN(feeNum) || feeNum <= 0) {
                if (postStatus !== "Paid") {
                    _writePostResult(r + 1, col, "Paid", null);
                    Logger.log("Row " + (r + 1) + " | " + userName + ": Fee is 0 inside cycle → Status recorded as Paid");
                }
                continue;
            }
        }

        // Stop Condition B: Recurrence Cycle Elapsed (Exceeded 21 Days)
        if (msgType === "CLOSED") {
            if (postStatus !== "Closed" && postStatus !== "Paid") {
                _writePostResult(r + 1, col, "Closed", null);
                Logger.log("Row " + (r + 1) + " | " + userName + ": Cycle exceeded limit of 21 days → Status recorded as Closed");
            }
            continue;
        }

        if (msgType === "PAY_REMINDER") {
            if (isNaN(feeNum) || feeNum <= 0) continue;
            if (preTimestamp.startsWith(todayStr)) continue;
            
            // Priority 1 = fresh message sequence (Pre)
            eligible.push({ sheetRow: r + 1, type: "PAY_REMINDER", priority: 1, userId: userId });
            Logger.log("  → ✅ QUEUED [PAY_REMINDER]");
            
        } else if (msgType === "DUE_REMINDER_FIRST") {
            if (postTimestamp.startsWith(todayStr)) continue;
            
            // Priority 1 = fresh message sequence (First Post)
            eligible.push({ sheetRow: r + 1, type: "DUE_REMINDER_FIRST", priority: 1, userId: userId });
            Logger.log("  → ✅ QUEUED [DUE_REMINDER_FIRST]");

        } else if (msgType === "DUE_REMINDER_REPEAT") {
            if (postTimestamp.startsWith(todayStr)) continue;
            
            // Priority 2 = repeated message (put backwards in queue safely)
            eligible.push({ sheetRow: r + 1, type: "DUE_REMINDER_REPEAT", priority: 2, userId: userId });
            Logger.log("  → ✅ QUEUED [DUE_REMINDER_REPEAT]");
        }
    }

    if (eligible.length === 0) {
        Logger.log("No reminders pending due limits at this exact cycle day.");
        return;
    }

    // Sort by priority logic (Pre/First Post are Priority 1, Repeat Post is Priority 2).
    // If priorities are identical, sort them exactly by their spreadsheet row order.
    eligible.sort((a, b) => {
        if (a.priority !== b.priority) return a.priority - b.priority;
        return a.sheetRow - b.sheetRow;
    });

    for (let i = 0; i < eligible.length; i++) {
        sheet.getRange(eligible[i].sheetRow, queueColIdx + 1).setValue((i + 1) + "|" + eligible[i].type);
        Logger.log("Queue rank " + (i + 1) + " assigned → row " + eligible[i].sheetRow + " (" + eligible[i].type + ")");
    }

    Logger.log("✅ Queue structure validated — " + eligible.length + " contact(s). Enacting first secure dispatch.");
    _nextDispatch();
}

// ═════════════════════════════════════════════════════════════
// 3. DISPATCHER — fired by random-delay triggers
// ═════════════════════════════════════════════════════════════

function dispatchNextReminder() {
    const tz = Session.getScriptTimeZone();
    const currentHour = parseInt(Utilities.formatDate(new Date(), tz, "H"), 10);
    
    // Halt dispatch immediately if crossing nightly AM/PM threshold window
    if (currentHour < 9 || currentHour >= 20) {
        Logger.log("Dispatcher strictly halted: Left allowable AM/PM timeframe (9 AM - 8 PM). Re-initiation programmed for 9 AM tomorrow.");
        return;
    }

    const sheet = findSheet("schedule contacts");
    if (!sheet) { _log("Schedule Contacts sheet not found in dispatcher."); return; }

    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return;

    const col = _buildColMap(sheet);
    const queueColIdx = col["Queue"];
    if (queueColIdx === undefined) return;
    const queueCol1 = queueColIdx + 1; 
    const idCol1 = col["User ID"] + 1;

    const totalCols = Math.max(sheet.getLastColumn(), SC_HEADERS.length);
    const data = sheet.getRange(2, 1, lastRow - 1, totalCols).getValues();

    // Look for rank 1
    let targetIdx = -1;
    let queuedType = "";
    for (let i = 0; i < data.length; i++) {
        const cellVal = String(data[i][queueColIdx] || "").trim();
        if (parseInt(cellVal, 10) === 1) { 
            targetIdx = i; 
            const parts = cellVal.split("|");
            if (parts.length > 1) queuedType = parts[1];
            break; 
        }
    }

    if (targetIdx === -1) {
        Logger.log("Dispatcher evaluated: Internal target queue is blank.");
        return;
    }

    const row = data[targetIdx];
    const sheetRow = targetIdx + 2; 

    const userId = String(row[col["User ID"]] || "").trim();
    const userName = String(row[col["User Name"]] || "").trim();
    const rawPhone = String(row[col["Cell No"]] || "").trim();
    const feeStr = String(row[col["Fee"]] || "").trim();
    const payDay = parseInt(row[col["Pay Date"]], 10);
    const pkg = String(row[col["Package"]] || "").trim();
    
    // Strict parsing ensures commas evaluate fully rather than truncating
    const cleanFee = feeStr.replace(/[^0-9.-]+/g, "");
    const feeNum = parseFloat(cleanFee);

    const phone = _normPhone(rawPhone);
    if (!phone) {
        Logger.log("❌ Dispatcher: invalid or corrupted phone string → row " + sheetRow);
        _log("Invalid phone string '" + rawPhone + "' skips execution block at dispatch.");
        const remaining = _shiftReminderQueue(sheet, userId, queueCol1, idCol1);
        if (remaining > 0) _nextDispatch();
        return;
    }

    let msgType = queuedType;
    if (!msgType) {
        // Fallback if queue didn't have type strings (backward safety)
        const configSheet = findSheet("config");
        const globalPayBuf = configSheet ? (parseInt(configSheet.getRange("B5").getValue(), 10) || 0) : 0;
        const globalDueBuf = configSheet ? (parseInt(configSheet.getRange("B6").getValue(), 10) || 0) : 0;
        const globalRepeatDue = configSheet ? (parseInt(configSheet.getRange("B7").getValue(), 10) || 0) : 0;
        let fallbackType = _checkCycle(payDay, globalPayBuf, globalDueBuf, globalRepeatDue);
        if (fallbackType === "DUE_WINDOW_IDLE") fallbackType = "DUE_REMINDER_REPEAT";
        msgType = fallbackType;
    }

    if (!msgType || (msgType !== "PAY_REMINDER" && msgType !== "DUE_REMINDER_FIRST" && msgType !== "DUE_REMINDER_REPEAT")) {
        Logger.log("❌ Dispatcher: Sequence mismatch. Target dropped from queue safely → row " + sheetRow);
        const remaining = _shiftReminderQueue(sheet, userId, queueCol1, idCol1);
        if (remaining > 0) _nextDispatch();
        return;
    }

    if ((msgType === "PAY_REMINDER" || msgType === "DUE_REMINDER_FIRST" || msgType === "DUE_REMINDER_REPEAT") && (isNaN(feeNum) || feeNum <= 0)) {
        Logger.log("Dispatcher: Queue halted for contact. Fee became 0 → row " + sheetRow);
        const remaining = _shiftReminderQueue(sheet, userId, queueCol1, idCol1);
        if (remaining > 0) _nextDispatch();
        return;
    }

    const templateType = (msgType === "DUE_REMINDER_FIRST" || msgType === "DUE_REMINDER_REPEAT") ? "DUE_REMINDER" : msgType;
    const template = getMessageTemplate(templateType);
    const timestamp = Utilities.formatDate(new Date(), tz, "dd-MM-yyyy HH:mm:ss");

    if (!template) {
        _log("Template empty. Cannot fulfill send intent for " + userName);
        if (msgType === "PAY_REMINDER") _writePreResult(sheetRow, col, "Failed — template empty", timestamp);
        else _writePostResult(sheetRow, col, "Failed — template empty", timestamp);
        
        const remaining = _shiftReminderQueue(sheet, userId, queueCol1, idCol1);
        if (remaining > 0) _nextDispatch();
        return;
    }

    const payDateLabel = payDay + " " + Utilities.formatDate(new Date(), tz, "MMMM yyyy");
    const message = template
        .replace(/\{User Name\}/gi, userName)
        .replace(/\{User ID\}/gi, userId)
        .replace(/\{Package\}/gi, pkg)
        .replace(/\{Fee\}/gi, feeStr)
        .replace(/\{Pay Date\}/gi, payDateLabel);

    Logger.log("Initiating target loop → " + userName + " | row " + sheetRow + " | Sequence: " + msgType);

    const result = sendWhatsAppMessage(phone, message);

    if (result.success) {
        if (msgType === "PAY_REMINDER") _writePreResult(sheetRow, col, "Sent", timestamp);
        else _writePostResult(sheetRow, col, "Sent", timestamp);
        Logger.log("✅ Message safely passed to endpoint.");
    } else {
        if (msgType === "PAY_REMINDER") _writePreResult(sheetRow, col, "Failed", timestamp);
        else _writePostResult(sheetRow, col, "Failed", timestamp);
        Logger.log("❌ Service failed internal response boundary.");
        _log("Connection failure returning upstream | " + userName + " | Error: " + result.error);
    }

    // Shift ID matching rather than precise row index calculation preventing ordering issues
    const remaining = _shiftReminderQueue(sheet, userId, queueCol1, idCol1);
    if (remaining > 0) {
        _nextDispatch();
    } else {
        Logger.log("✅ The active queued memory chunk has been finalized completely.");
    }
}

// ═════════════════════════════════════════════════════════════
// 4. QUEUE SHIFT HELPER  
// ═════════════════════════════════════════════════════════════

function _shiftReminderQueue(sheet, sentUserId, queueCol1, idCol1) {
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return 0;

    const rangeQ = sheet.getRange(2, queueCol1, lastRow - 1, 1);
    const rangeID = sheet.getRange(2, idCol1, lastRow - 1, 1);
    const valsQ = rangeQ.getValues();
    const valsID = rangeID.getValues();
    let remaining = 0;
    
    // Safeguard array references against empty cell bounds
    const sentIdNormalize = String(sentUserId).trim();

    for (let i = 0; i < valsQ.length; i++) {
        const rowUserId = String(valsID[i][0] || "").trim();
        const rawQ = String(valsQ[i][0] || "").trim();
        const q = parseInt(rawQ, 10);
        
        // Preserve string tag (e.g. "|PAY_REMINDER")
        let tag = "";
        const pIdx = rawQ.indexOf("|");
        if (pIdx !== -1) tag = rawQ.substring(pIdx);

        // Wipe position if we explicitly match ID
        if (rowUserId === sentIdNormalize && sentIdNormalize !== "") {
            valsQ[i][0] = ""; 
        } else if (!isNaN(q) && q > 0) {
            // Shift unfulfilled blocks one spot lower uniformly
            const newPos = q - 1;
            valsQ[i][0] = newPos > 0 ? (newPos + tag) : "";
            if (newPos > 0) remaining++;
        }
    }

    rangeQ.setValues(valsQ);
    return remaining;
}

// ═════════════════════════════════════════════════════════════
// 5. TRIGGER MANAGEMENT + RANDOM UNIQUE DELAYS
// ═════════════════════════════════════════════════════════════

function installTrigger() {
    const fn = "checkAndQueueReminders";
    ScriptApp.getProjectTriggers().forEach(t => {
        if (t.getHandlerFunction() === fn) ScriptApp.deleteTrigger(t);
    });
    ScriptApp.newTrigger(fn).timeBased().everyMinutes(5).create();
    SpreadsheetApp.getUi().alert(
        "✅ Trigger Loop Enacted",
        "The system activates checks automatically.\n" +
        "Messages explicitly limited spanning 9:00 AM to 8:00 PM to circumvent blocking.\n" +
        "Random intervals established uniformly spanning 30s to 180s.\n\n" +
        "Keep tabs on the Queue column for live outputs.",
        SpreadsheetApp.getUi().ButtonSet.OK
    );
}

function removeTriggers() {
    const fns = ["checkAndQueueReminders", "dispatchNextReminder"];
    let n = 0;
    ScriptApp.getProjectTriggers().forEach(t => {
        if (fns.includes(t.getHandlerFunction())) { ScriptApp.deleteTrigger(t); n++; }
    });
    SpreadsheetApp.getUi().alert("🗑️ Removed " + n + " reminder trigger(s).");
}

function _nextDispatch() {
    ScriptApp.getProjectTriggers().forEach(t => {
        if (t.getHandlerFunction() === "dispatchNextReminder") ScriptApp.deleteTrigger(t);
    });
    
    // Implementation: Ensure a unique pattern avoiding exact timestamps: Random bounded strictly between 30 and 180 sec.
    const sec = Math.floor(Math.random() * (180 - 30 + 1)) + 30;
    
    ScriptApp.newTrigger("dispatchNextReminder").timeBased().after(sec * 1000).create();
    Logger.log("⏱️ Future target event sequenced automatically globally in ~" + sec + "s");
}

// ═════════════════════════════════════════════════════════════
// 6. WRITERS AND UTILITY CONTROLLERS
// ═════════════════════════════════════════════════════════════

function _ensureHeaders(sheet) {
    const totalCols = Math.max(sheet.getLastColumn(), SC_HEADERS.length);
    const headers = sheet.getRange(1, 1, 1, totalCols).getValues()[0];
    SC_HEADERS.forEach((name, i) => {
        if (String(headers[i] || "").trim() !== name) {
            sheet.getRange(1, i + 1).setValue(name).setFontWeight("bold");
        }
    });
}

function _writePostResult(rowIndex, col, status, timestamp) {
    try {
        const sheet = findSheet("schedule contacts");
        if (!sheet) return;
        const statusIdx = col["Post Reminder Status"];
        const tsIdx = col["Post Reminder Timestamp"];
        if (statusIdx !== undefined)
            sheet.getRange(rowIndex, statusIdx + 1).setValue(status);
        if (tsIdx !== undefined && timestamp) {
            const tsRange = sheet.getRange(rowIndex, tsIdx + 1);
            tsRange.setNumberFormat("@");  
            tsRange.setValue(timestamp);
        }
    } catch (e) {
        Logger.log("❌ Post result generic fault row " + rowIndex + ": " + e.message);
    }
}

function _writePreResult(rowIndex, col, status, timestamp) {
    try {
        const sheet = findSheet("schedule contacts");
        if (!sheet) return;
        const statusIdx = col["Pre Reminder Status"];
        const tsIdx = col["Pre Reminder Timestamp"];
        if (statusIdx !== undefined)
            sheet.getRange(rowIndex, statusIdx + 1).setValue(status);
        if (tsIdx !== undefined && timestamp) {
            const tsRange = sheet.getRange(rowIndex, tsIdx + 1);
            tsRange.setNumberFormat("@"); 
            tsRange.setValue(timestamp);
        }
    } catch (e) {
        Logger.log("❌ Pre result generic fault row " + rowIndex + ": " + e.message);
    }
}

function _log(message) {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let log = findSheet("logs");
    if (!log) {
        log = ss.insertSheet("Logs");
        log.getRange(1, 1, 1, 3)
            .setValues([["Timestamp", "Error Message", "Details"]])
            .setFontWeight("bold");
    }
    log.appendRow([new Date(), message, ""]);
}

function runNow() {
    Logger.log("══ Manual runNow() Invocation Endpoint ══");
    checkAndQueueReminders();
}
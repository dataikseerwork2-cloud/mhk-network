// /**
//  * ════════════════════════════════════════════════════════════════════════════
//  * 0_Shared.gs — Shared Utility Functions
//  * ════════════════════════════════════════════════════════════════════════════
//  *
//  * This file is prefixed 0_ so GAS compiles it before all other files.
//  * Every function here is available to ContactSync.gs, 3_Orchestration.gs,
//  * 4_MessageSender.gs, 5_CustomMessaging.gs, and 6_Menu.gs.
//  *
//  * Functions defined here must NOT be defined in any other .gs file.
//  */

// /**
//  * Builds a header-name → 0-based-index map from a sheet's first row.
//  * Example: col["Queue"] === 7  means Queue is in the 8th column (col H).
//  *
//  * @param  {Sheet} sheet
//  * @returns {Object} e.g. { "Enable": 0, "User ID": 1, "Queue": 7, ... }
//  */
// function _buildColMap(sheet) {
//   const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
//   const col = {};
//   headers.forEach((h, i) => {
//     if (h !== "" && h !== null) col[String(h).trim()] = i;
//   });
//   return col;
// }

// /**
//  * Safely reads a timestamp cell value from a sheet and returns it as a
//  * formatted string "dd-MM-yyyy HH:mm:ss".
//  *
//  * Timestamp cells are now written with setNumberFormat("@") so GAS stores
//  * them as plain text and always returns a string on read.
//  * The Date branch below is kept as a safety fallback for any old cells
//  * that were written before this fix and still hold a Date object.
//  *
//  * @param  {*}      val  — raw cell value from getValues()
//  * @param  {string} tz   — script timezone from Session.getScriptTimeZone()
//  * @returns {string}     — "dd-MM-yyyy HH:mm:ss" or "" if blank
//  */
// function _readTimestamp(val, tz) {
//   if (val === "" || val === null || val === undefined) return "";
//   if (val instanceof Date) {
//     return Utilities.formatDate(val, tz, "dd-MM-yyyy HH:mm:ss");
//   }
//   return String(val).trim();
// }

// /**
//  * Normalises a Pakistani phone number to international format without +.
//  * Examples:
//  *   "0300-1234567"  → "923001234567"
//  *   "+92 300 1234567" → "923001234567"
//  *
//  * @param  {string} raw
//  * @returns {string|null} normalised number, or null if invalid
//  */
// function _normPhone(raw) {
//   let n = String(raw).replace(/[\s\-\(\)\+\.]/g, "");
//   if (n.startsWith("0")) n = "92" + n.slice(1);
//   return /^\d{10,15}$/.test(n) ? n : null;
// }


/**
 * ════════════════════════════════════════════════════════════════════════════
 * 0_Shared.gs — Shared Utility Functions
 * ════════════════════════════════════════════════════════════════════════════
 *
 * This file is prefixed 0_ so GAS compiles it before all other files.
 * Every function here is available to ContactSync.gs, 3_Orchestration.gs,
 * 4_MessageSender.gs, 5_CustomMessaging.gs, and 6_Menu.gs.
 *
 * Functions defined here must NOT be defined in any other .gs file.
 */

/**
 * Builds a header-name → 0-based-index map from a sheet's first row.
 * Example: col["Queue"] === 7  means Queue is in the 8th column (col H).
 *
 * @param  {Sheet} sheet
 * @returns {Object} e.g. { "Enable": 0, "User ID": 1, "Queue": 7, ... }
 */
function _buildColMap(sheet) {
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const col = {};
    headers.forEach((h, i) => {
        if (h !== "" && h !== null) col[String(h).trim()] = i;
    });
    return col;
}

/**
 * Safely reads a timestamp cell value from a sheet and returns it as a
 * formatted string "dd-MM-yyyy HH:mm:ss".
 *
 * Timestamp cells are now written with setNumberFormat("@") so GAS stores
 * them as plain text and always returns a string on read.
 * The Date branch below is kept as a safety fallback for any old cells
 * that were written before this fix and still hold a Date object.
 *
 * @param  {*}      val  — raw cell value from getValues()
 * @param  {string} tz   — script timezone from Session.getScriptTimeZone()
 * @returns {string}     — "dd-MM-yyyy HH:mm:ss" or "" if blank
 */
function _readTimestamp(val, tz) {
    if (val === "" || val === null || val === undefined) return "";
    if (val instanceof Date) {
        return Utilities.formatDate(val, tz, "dd-MM-yyyy HH:mm:ss");
    }
    return String(val).trim();
}

/**
 * Normalises a Pakistani phone number to international format without +.
 * Examples:
 *   "0300-1234567"  → "923001234567"
 *   "+92 300 1234567" → "923001234567"
 *
 * @param  {string} raw
 * @returns {string|null} normalised number, or null if invalid
 */
function _normPhone(raw) {
    let n = String(raw).replace(/[\s\-\(\)\+\.]/g, "");
    if (n.startsWith("00")) n = n.slice(2);
    else if (n.startsWith("0")) n = "92" + n.slice(1);
    return /^\d{10,15}$/.test(n) ? n : null;
}
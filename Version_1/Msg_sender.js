/**
 * ════════════════════════════════════════════════════════════════════════════
 * 4_MessageSender.gs
 * ════════════════════════════════════════════════════════════════════════════
 *
 * - findSheet()          → emoji-tolerant sheet finder
 * - getConfig()          → reads ⚙️ Config sheet (col A = key, col B = value)
 * - getMessageTemplate() → reads 💬 Message sheet:
 *                            B2 = Pay Date Reminder template (PAY_REMINDER)
 *                            C2 = Due Date Reminder template (DUE_REMINDER)
 * - sendWhatsAppMessage()→ sends via api.net.pk
 * - testSendManual()     → RUN THIS FIRST to verify API credentials
 */

// ─────────────────────────────────────────────────────────────
// SHEET FINDER
// ─────────────────────────────────────────────────────────────

/**
 * Finds a sheet whose name contains the keyword (case-insensitive).
 * Handles emoji prefixes like "⚙️ Config", "💬 Message", "📋 Contact".
 */
function findSheet(keyword) {
  const ss = SpreadsheetApp.openById(CONFIG.SS_ID);
  const sheets = ss.getSheets();
  const lower  = keyword.toLowerCase().trim();
  for (const s of sheets) {
    if (s.getName().toLowerCase().includes(lower)) return s;
  }
  return null;
}

// ─────────────────────────────────────────────────────────────
// CONFIG
// ─────────────────────────────────────────────────────────────

function getConfig(key) {
  const sheet = findSheet("config");
  if (!sheet) { Logger.log("❌ Config sheet not found for key: " + key); return ""; }
  const data = sheet.getDataRange().getValues();
  for (let i = 0; i < data.length; i++) {
    if (String(data[i][0]).trim() === String(key).trim()) {
      return String(data[i][1]).trim();
    }
  }
  Logger.log("⚠️ Config key not found: " + key);
  return "";
}

// ─────────────────────────────────────────────────────────────
// MESSAGE TEMPLATE — reads 💬 Message sheet
//   B2 → PAY_REMINDER  (Pay Date Reminder column)
//   C2 → DUE_REMINDER  (Due Date Reminder column)
// ─────────────────────────────────────────────────────────────

/**
 * Returns the message template for the given reminder type.
 *
 * @param {string} msgType  "PAY_REMINDER" → reads B2
 *                          "DUE_REMINDER" → reads C2
 *                          omitted/other  → falls back to B2
 */
function getMessageTemplate(msgType) {
  const sheet = findSheet("message");
  if (!sheet) {
    Logger.log("❌ Message sheet not found.");
    return "";
  }

  // Decide which cell to read
  const cell = (msgType === "DUE_REMINDER") ? "C2" : "B2";

  const val = String(sheet.getRange(cell).getValue() || "").trim();
  Logger.log(
    "📝 Template [" + (msgType || "default") + "] from " + cell + ": " +
    val.substring(0, 80) + (val.length > 80 ? "..." : "")
  );
  return val;
}

// ─────────────────────────────────────────────────────────────
// WHATSAPP SENDER
// ─────────────────────────────────────────────────────────────

const WA_API_URL = "https://api.net.pk/api/send/whatsapp";

/**
 * Sends a WhatsApp message via api.net.pk.
 *
 * @param  {string} phone    International format no + (e.g. 923001234567)
 * @param  {string} message  Plain text body
 * @returns {{ success: boolean, messageId: string|null, error: string|null }}
 */
function sendWhatsAppMessage(phone, message) {
  const secret  = getConfig("API_SECRET");
  const account = getConfig("WHATSAPP_ACCOUNT_ID");

  if (!secret)  return { success: false, messageId: null, error: "API_SECRET missing in Config sheet." };
  if (!account) return { success: false, messageId: null, error: "WHATSAPP_ACCOUNT_ID missing in Config sheet." };
  if (!phone)   return { success: false, messageId: null, error: "Phone number is empty." };
  if (!message) return { success: false, messageId: null, error: "Message body is empty." };

  const payload = {
    secret    : secret,
    account   : account,
    recipient : String(phone).trim(),
    type      : "text",
    message   : String(message).trim(),
    priority  : "1"
  };

  Logger.log("📤 Sending to: " + phone);

  try {
    const response = UrlFetchApp.fetch(WA_API_URL, {
      method             : "POST",
      contentType        : "application/x-www-form-urlencoded",
      payload            : payload,
      muteHttpExceptions : true
    });

    const code   = response.getResponseCode();
    const body   = response.getContentText();
    Logger.log("📥 HTTP " + code + " | " + body);

    let result = {};
    try { result = JSON.parse(body); } catch (_) { result = { message: body }; }

    if (result.status === 200 || result.status === "200") {
      const msgId = (result.data && result.data.messageId) ? result.data.messageId : null;
      Logger.log("✅ Sent → " + phone + " | ID: " + msgId);
      return { success: true, messageId: msgId, error: null };
    }

    const err = result.message || result.error || ("HTTP " + code);
    Logger.log("❌ Failed → " + phone + " | " + err);
    return { success: false, messageId: null, error: err };

  } catch (e) {
    Logger.log("❌ Exception → " + phone + " | " + e.message);
    return { success: false, messageId: null, error: e.message };
  }
}
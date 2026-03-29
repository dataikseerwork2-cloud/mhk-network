/**
 * ════════════════════════════════════════════════════════════════════════════
 * 6_Menu.gs — Automation Menu (Custom Google Sheets Menu)
 * ════════════════════════════════════════════════════════════════════════════
 *
 * Installs the top-level "Automation Menu" when the spreadsheet opens.
 *
 * MENU STRUCTURE
 * ─────────────────────────────────────────────────────────────────────────
 *   Automation Menu
 *   ├── 📅 Schedule Reminders       → installTrigger()
 *   ├── 📤 Bulk Message             → sendCustomContactMessages()
 *   ├── ─────────────────────────
 *   ├── ↩ Reset Custom Send Status  → resetCustomContactsStatus()
 *   └── 🛑 Stop Sending Messages    → stopAllMessaging()
 */

// ─────────────────────────────────────────────────────────────
// AUTO-INSTALLS ON SPREADSHEET OPEN
// ─────────────────────────────────────────────────────────────

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("Automation Menu")

    // ── Primary actions ────────────────────────────────────
    .addItem("📅  Schedule Reminders",        "installTrigger")
    .addItem("📤  Bulk Message",              "sendCustomContactMessages")

    .addSeparator()

    // ── Management ─────────────────────────────────────────
    .addItem("↩  Reset Custom Send Status",  "resetCustomContactsStatus")
    .addItem("🛑  Stop Sending Messages",     "stopAllMessaging")

    .addToUi();
}

// ─────────────────────────────────────────────────────────────
// INSTALL onOpen AS AN INSTALLABLE TRIGGER
// ─────────────────────────────────────────────────────────────
// Run this function ONCE manually if the menu doesn't appear
// automatically (e.g. after a fresh copy of the spreadsheet).

function installOnOpenTrigger() {
  // Remove any existing onOpen triggers to avoid duplicates
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === "onOpen") ScriptApp.deleteTrigger(t);
  });

  ScriptApp.newTrigger("onOpen")
    .forSpreadsheet(SpreadsheetApp.getActiveSpreadsheet())
    .onOpen()
    .create();

  SpreadsheetApp.getUi().alert(
    "✅ Menu Trigger Installed",
    "The Automation Menu will now appear every time this spreadsheet is opened.",
    SpreadsheetApp.getUi().ButtonSet.OK
  );
  Logger.log("onOpen trigger installed.");
}
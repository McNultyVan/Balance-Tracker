/* exported onOpen, btSetupOrRepairConfiguration, btAnalyzeImportInbox,
   btImportValidInboxFiles, btRunWorkbookHealthAudit, btRunPrivacyCheck, btOpenReport */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu(BT.Config.projectName)
    .addItem("Setup / Repair Configuration", "btSetupOrRepairConfiguration")
    .addItem("Analyze Import Inbox", "btAnalyzeImportInbox")
    .addItem("Import Valid Inbox Files", "btImportValidInboxFiles")
    .addSeparator()
    .addItem("Run Workbook Health Audit", "btRunWorkbookHealthAudit")
    .addItem("Run Privacy check", "btRunPrivacyCheck")
    .addSeparator()
    .addItem("Open Import / Health Report", "btOpenReport")
    .addToUi();
}

function btSetupOrRepairConfiguration() {
  var preview = btRunMenuAction("Setup Preview", function () { return BT.Setup.run(false); });
  if (!preview || preview.status !== "PREVIEW") return preview;
  var details = preview.summary.length ? preview.summary.join("\n") : "No workbook changes are required.";
  var response = SpreadsheetApp.getUi().alert(
    "Apply Budget Tracker Setup?",
    details + "\n\nA pre-change backup will be created before workbook changes.",
    SpreadsheetApp.getUi().ButtonSet.YES_NO
  );
  if (response !== SpreadsheetApp.getUi().Button.YES) return { status: "CANCELLED" };
  return btRunMenuAction("Setup", function () { return BT.Setup.run(true); });
}

function btAnalyzeImportInbox() {
  return btRunMenuAction("Analyze Import Inbox", function () { return BT.ImportController.analyze(); });
}

function btImportValidInboxFiles() {
  var response = SpreadsheetApp.getUi().alert(
    "Import approved files?",
    "This carries out the last analysis after checking that its files and destination ledgers have not changed since, creates a backup, writes only the approved new rows, and moves the imported files. Changed files stay in the Inbox.",
    SpreadsheetApp.getUi().ButtonSet.YES_NO
  );
  if (response !== SpreadsheetApp.getUi().Button.YES) return { status: "CANCELLED" };
  return btRunMenuAction("Import Valid Inbox Files", function () { return BT.ImportController.importApproved(true); });
}

function btRunWorkbookHealthAudit() {
  return btRunMenuAction("Workbook Health Audit", function () { return BT.HealthAudit.run(); });
}

function btRunPrivacyCheck() {
  return btRunMenuAction("Privacy Check", function () { return BT.Sanitizer.privacyCheck({ confirm: btConfirmExternalPrivacy }); });
}

// Asks before Privacy Check changes cells outside the enabled ledgers. Each line is one sheet and
// column with its first sanitized replacement and a cell count; no original value is shown.
function btConfirmExternalPrivacy(lines) {
  var ui = SpreadsheetApp.getUi();
  var shown = lines.slice(0, 25);
  if (lines.length > shown.length) shown.push("…and " + (lines.length - shown.length) + " more sheet columns");
  var response = ui.alert(
    "Fix account numbers outside ledgers?",
    "Privacy check found account numbers outside the enabled ledgers:\n\n" + shown.join("\n") +
      "\n\nReplace them with their last four? A pre-change backup is created first. Ledger fixes are applied either way; " +
      "if you choose No, these cells stay unchanged and are listed as pending in _Budget Tracker.",
    ui.ButtonSet.YES_NO
  );
  return response === ui.Button.YES;
}

function btOpenReport() {
  return BT.Reporting.open();
}

function btRunMenuAction(label, callback) {
  try {
    var result = callback();
    var partial = result && (result.remainingErrors > 0 || result.errors > 0 || result.rejected > 0 || result.blocked > 0 || result.pending > 0);
    SpreadsheetApp.getActiveSpreadsheet().toast(label + (partial ? " completed with issues. Open _Budget Tracker." : " completed. Open _Budget Tracker."), "Budget Tracker", 10);
    return result;
  } catch (error) {
    var code = BT.Util.safeError(error);
    var detail = error && error.message ? String(error.message) : "";
    try { BT.Reporting.failure(label, error); } catch { /* Setup may not have created the status sheet. */ }
    var recovery = error && error.backup ? " A pre-change backup was created before workbook changes." : "";
    var suffix = detail && detail !== code ? "\n\nDetail: " + detail : "";
    SpreadsheetApp.getUi().alert(label + " failed: " + code + "." + recovery + " Open _Budget Tracker for the next action." + suffix);
    return { status: "FAILED", reason: code };
  }
}

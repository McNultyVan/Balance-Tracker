/* exported btBuildInfo, btIntegrationDescribeEnvironment,
   btIntegrationRunReadOnly, btIntegrationCapabilitySpike,
   btIntegrationSetupAndAudit */

function btBuildInfo() {
  return BT.Util.describeEnvironment();
}

function btIntegrationDescribeEnvironment() {
  return BT.Util.describeEnvironment();
}

function btIntegrationRunReadOnly() {
  var spreadsheet = BT.Util.requireDevSpreadsheet();
  var names = spreadsheet.getSheets().map(function (sheet) {
    return sheet.getName();
  });
  var ledgerNames = BT.SourceRegistry.ledgerSheetNames();
  var missing = ledgerNames.filter(function (name) {
    return names.indexOf(name) === -1;
  });

  return {
    buildId: BT.Util.getBuildId(),
    environment: BT.Config.expectedEnvironment,
    sheetCount: names.length,
    requiredLedgerCount: ledgerNames.length,
    missingRequiredLedgers: missing
  };
}

function btIntegrationCapabilitySpike() {
  var spreadsheet = BT.Util.requireDevSpreadsheet();
  return BT.Util.withDocumentLock(function () {
    var workbookFile = DriveApp.getFileById(spreadsheet.getId());
    var parents = workbookFile.getParents();
    if (!parents.hasNext()) throw new Error("WORKBOOK_PARENT_FOLDER_REQUIRED");
    var parent = parents.next();
    var token = Utilities.getUuid();
    var root = null;
    var copy = null;
    try {
      root = parent.createFolder("Budget Tracker Capability Spike " + token);
      var sourceFolder = root.createFolder("Source");
      var destinationFolder = root.createFolder("Destination");
      var harmless = sourceFolder.createFile("harmless.txt", "Budget Tracker capability test", "text/plain");
      harmless.moveTo(destinationFolder);
      copy = workbookFile.makeCopy("Capability Copy " + token, root);
      var opened = SpreadsheetApp.openById(copy.getId());
      if (opened.getSheets().length !== spreadsheet.getSheets().length) throw new Error("CAPABILITY_COPY_MISMATCH");
      return { status: "PASS", folderCreate: true, fileMove: true, workbookCopy: true, copyOpen: true };
    } finally {
      if (copy) copy.setTrashed(true);
      if (root) root.setTrashed(true);
    }
  });
}

function btIntegrationSetupAndAudit() {
  var setup = BT.Setup.run();
  var audit = BT.HealthAudit.run();
  return { status: "PASS", setup: setup.status, findings: audit.findings, errors: audit.errors };
}

BT.HealthAudit = {
  finding: function (sheet, severity, code, details, rows, scope) {
    var parsed = rows || [];
    if (!parsed.length) {
      var match = String(details || "").match(/^Rows?\s+([0-9, ]+)$/);
      if (match) parsed = match[1].split(",").map(function (value) { return Number(value.trim()); }).filter(Boolean);
      var single = String(details || "").match(/^Row\s+(\d+)$/);
      if (single) parsed = [Number(single[1])];
    }
    return { sheet: sheet, severity: severity, code: code, details: details, rows: parsed,
      scope: scope || (parsed.length ? "" : sheet + "-level") };
  },

  adapterForSheet: function (targetSheet, headers, accountId, configuration) {
    var candidates = (configuration ? BT.SourceRegistry.resolved(configuration) : BT.SourceRegistry.all()).filter(function (adapter) {
      return accountId ? adapter.accountId === accountId : adapter.destinationTab === targetSheet;
    });
    candidates.sort(function (left, right) {
      return Math.max.apply(null, right.acceptedHeaders.map(function (item) { return item.length; })) - Math.max.apply(null, left.acceptedHeaders.map(function (item) { return item.length; }));
    });
    return candidates.find(function (adapter) {
      return adapter.acceptedHeaders.some(function (accepted) {
        return accepted.every(function (header) {
          var field = adapter.mapping[header];
          return headers.indexOf(header) !== -1 || headers.indexOf(BT.Schema.destinationHeader(adapter, field)) !== -1;
        });
      });
    }) || null;
  },

  regionDetails: {
    NATIVE_TABLE_REQUIRED: "No native Google Sheets table starts at the ledger header",
    ADJACENT_LEDGER_CONTENT: "Content touches the right or bottom edge of the ledger table"
  },

  // Answers one question per ledger: can the importer read and append to it safely without changing
  // its structure? Only the ledger's native table is inspected; separated content elsewhere on the
  // sheet is not ledger content. Optional audit columns and cached state are not health conditions.
  scan: function () {
    var spreadsheet = BT.Util.requireInstallationSpreadsheet();
    var findings = [];
    var configSheet = spreadsheet.getSheetByName(BT.Config.configSheet);
    var configuration = configSheet && configSheet.getLastRow() ? BT.Setup.routingConfiguration(spreadsheet) : null;
    var metadata = BT.Tables.metadata(spreadsheet);
    BT.Setup.enabledLedgerAccounts(spreadsheet).forEach(function (installed) {
      var sheetName = installed.destinationTab;
      var sheet = installed.sheet;
      if (!sheet) {
        findings.push(BT.HealthAudit.finding(sheetName, "ERROR", "MISSING_SHEET", "Required ledger is absent"));
        return;
      }
      var region;
      try {
        region = BT.Tables.ledgerRegion(spreadsheet, sheet, BT.Schema.ledgerHeaderRow(sheet, installed.accountId), installed.accountId, { metadata: metadata });
      } catch (error) {
        findings.push(BT.HealthAudit.finding(sheetName, "ERROR", BT.Util.safeError(error), "The ledger table cannot be identified"));
        return;
      }
      if (region.issue) {
        findings.push(BT.HealthAudit.finding(sheetName, "ERROR", region.issue, BT.HealthAudit.regionDetails[region.issue]));
        return;
      }
      var headerRow = region.headerRow;
      var headers = region.headers;
      var body = region.body;
      var rowNumber = function (offset) { return offset + headerRow + 1; };
      var nonblankHeaders = headers.filter(Boolean);
      if (new Set(nonblankHeaders).size !== nonblankHeaders.length) findings.push(BT.HealthAudit.finding(sheetName, "ERROR", "DUPLICATE_HEADER", "Duplicate destination header", [], sheetName + " header row " + headerRow));
      headers.forEach(function (header, column) {
        if (!header && body.some(function (row) { return row[column] !== ""; })) findings.push(BT.HealthAudit.finding(sheetName, "ERROR", "BLANK_HEADER", "Column " + (column + 1), [], sheetName + " header row " + headerRow));
      });
      var adapter = BT.HealthAudit.adapterForSheet(sheetName, headers, installed.accountId, configuration);
      if (!adapter) findings.push(BT.HealthAudit.finding(sheetName, "ERROR", "UNRECOGNIZED_LEDGER_SCHEMA", "No supported adapter matches the ledger headers"));
      if (adapter) {
        var expectedBusiness = adapter.fields.map(function (field) { return BT.Schema.destinationHeader(adapter, field); });
        var missingBusiness = adapter.fields.filter(function (field) {
          var destination = BT.Schema.destinationHeader(adapter, field);
          var source = Object.keys(adapter.mapping).find(function (header) { return adapter.mapping[header] === field; });
          return headers.indexOf(destination) === -1 && headers.indexOf(source) === -1;
        }).map(function (field) { return BT.Schema.destinationHeader(adapter, field); });
        if (missingBusiness.length) findings.push(BT.HealthAudit.finding(sheetName, "ERROR", "MISSING_BUSINESS_HEADER", missingBusiness.join(", ")));
        var actualBusiness = headers.filter(function (header) { return expectedBusiness.indexOf(header) !== -1; });
        if (actualBusiness.length === expectedBusiness.length && actualBusiness.join("\u001f") !== expectedBusiness.join("\u001f")) findings.push(BT.HealthAudit.finding(sheetName, "INFO", "NONCANONICAL_COLUMN_ORDER", "Column order preserved pending dependency review"));
      }
      var known = BT.Schema.recognizedHeadersForAccount(installed.accountId).concat(["Notes"]);
      headers.forEach(function (header, column) {
        var populatedRows = body.map(function (row, offset) { return row[column] !== "" ? rowNumber(offset) : null; }).filter(Boolean);
        if (header && known.indexOf(header) === -1 && populatedRows.length) {
          findings.push(BT.HealthAudit.finding(sheetName, "ERROR", "UNKNOWN_NONEMPTY_COLUMN", header, populatedRows));
        }
      });
      var seenNonblank = false;
      var blankAfterData = false;
      body.forEach(function (row, offset) {
        var nonblank = !BT.Tables.isBlankRow(row);
        if (nonblank && blankAfterData) findings.push(BT.HealthAudit.finding(sheetName, "WARN", "BLANK_GAP", "Data resumes at row " + rowNumber(offset), [rowNumber(offset)]));
        if (nonblank) seenNonblank = true;
        if (!nonblank && seenNonblank) blankAfterData = true;
      });
      headers.forEach(function (header, accountColumn) {
        var accountRows = body.map(function (row, offset) {
          return /^\d{9,17}$/.test(String(row[accountColumn]).replace(/\D/g, "")) ? rowNumber(offset) : null;
        }).filter(Boolean);
        if (/account number|routing number/i.test(header) && accountRows.length) {
          findings.push(BT.HealthAudit.finding(sheetName, "ERROR", "FULL_ACCOUNT_NUMBER_EXPOSURE", header, accountRows));
        }
      });
      var exposedRows = [];
      body.forEach(function (row, offset) {
        if (headers.some(function (header, column) {
          return /memo|description|name/i.test(header) && BT.Sanitizer.containsProhibited(row[column]);
        })) exposedRows.push(rowNumber(offset));
      });
      if (exposedRows.length) findings.push(BT.HealthAudit.finding(sheetName, "ERROR", "ACCOUNT_NUMBER_IN_TEXT", "Affected rows=" + exposedRows.length, exposedRows));
      if (adapter) {
        body.forEach(function (row, offset) {
          if (BT.Tables.isBlankRow(row)) return;
          try {
            var mapped = BT.Adapters.mapFields(adapter, BT.Adapters.sourceObject(adapter, headers, row));
            BT.Identity.fingerprint(adapter, mapped, adapter.weakFields);
          } catch (error) {
            findings.push(BT.HealthAudit.finding(sheetName, "ERROR", BT.Util.safeError(error), "Row " + rowNumber(offset)));
          }
        });
      }
    });
    return { spreadsheet: spreadsheet, findings: findings };
  },

  run: function () {
    return BT.Util.withDocumentLock(function () {
      var audit = BT.HealthAudit.scan();
      var caseKeys = BT.Review.recordFindings("Workbook Health", audit.findings);
      BT.Reporting.show("Workbook Health", audit.findings.length ? audit.findings.map(function (finding, index) {
        return { item: finding.sheet + " / " + finding.code, status: finding.severity,
          details: BT.Reporting.explain(finding.code) + " " + finding.details,
          affectedRows: finding.rows.length ? BT.Reporting.formatRows(finding.sheet, finding.rows) : finding.scope,
          reviewCase: caseKeys[index] || "" };
      }) : [{ item: "Phase 1 ledgers", status: "PASS", details: "No findings" }]);
      return {
        findings: audit.findings.length,
        errors: audit.findings.filter(function (finding) { return finding.severity === "ERROR"; }).length,
        warnings: audit.findings.filter(function (finding) { return finding.severity === "WARN"; }).length
      };
    });
  }
};

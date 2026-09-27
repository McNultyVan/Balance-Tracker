BT.Setup = {
  configSections: Object.freeze({ accounts: "[Accounts]", sourceFormats: "[Source Formats]", rules: "[Detection Rules]", headerAliases: "[Header Aliases]" }),
  accountHeaders: Object.freeze(["Account ID", "Destination Workbook", "Destination Tab", "Enabled"]),
  sourceFormatHeaders: Object.freeze(["Source Format ID", "Account ID", "Format Description", "Data Through Field", "Identity Strategy", "Enabled"]),
  ruleHeaders: Object.freeze(["Source Format ID", "Evidence Type", "Evidence Value", "Enabled"]),
  headerAliasHeaders: Object.freeze(["Source Format ID", "Expected Header", "Alternate Import Header", "Enabled"]),
  legacyLogHeaders: Object.freeze(["Timestamp", "Operation", "Drive File ID", "File Hash", "Adapter", "Target", "New", "Duplicate", "Conflict", "Status", "Reason"]),
  logHeaders: Object.freeze(["Timestamp", "Operation", "Drive File ID", "File Hash", "Account ID", "Source Format", "Destination Tab", "New", "Duplicate", "Conflict", "Status", "Reason"]),

  verifyWorkbook: function (spreadsheet) {
    var names = spreadsheet.getSheets().map(function (sheet) { return sheet.getName(); });
    var configSheet = spreadsheet.getSheetByName(BT.Config.configSheet);
    var useInstalled = configSheet && configSheet.getLastRow();
    var accounts = useInstalled ? BT.Setup.installedAccounts(spreadsheet, false) : BT.SourceRegistry.allAccounts().map(function (account) {
      return { accountId: account.accountId, destinationTab: account.destinationTab, sheet: spreadsheet.getSheetByName(account.destinationTab) };
    });
    var missing = accounts.filter(function (account) { return !account.sheet; }).map(function (account) { return account.destinationTab; });
    if (missing.length) throw new Error("INVALID_WORKBOOK_SHAPE: missing required ledgers");
    accounts.forEach(function (account) {
      var sheet = account.sheet;
      var headerRow = BT.Schema.ledgerHeaderRow(sheet, account.accountId);
      var headers = sheet.getRange(headerRow, 1, 1, Math.max(1, sheet.getLastColumn())).getValues()[0].map(function (value) { return String(value).trim(); });
      if (!headers.some(Boolean)) throw new Error("INVALID_WORKBOOK_SHAPE: blank ledger header");
      var known = BT.Schema.recognizedHeadersForAccount(account.accountId);
      if (!headers.some(function (header) { return known.indexOf(header) !== -1; })) throw new Error("INVALID_WORKBOOK_SHAPE: unrecognized ledger header");
    });
    return { sheetCount: names.length, requiredLedgerCount: accounts.length };
  },

  // Runs one Setup mutation and, on failure, names the sheet and operation alongside the original
  // reason, so a bare API "Internal error encountered" never reaches the user without context.
  step: function (sheetName, operation, callback) {
    try {
      return callback();
    } catch (error) {
      var message = error && error.message ? String(error.message) : String(error);
      if (message.indexOf("SETUP_FAILED: ") === 0) throw error;
      throw new Error("SETUP_FAILED: Sheet: " + sheetName + " | Operation: " + operation + " | Reason: " + message);
    }
  },

  getOrCreateFolder: function (parent, propertyName, folderName) {
    var properties = BT.Util.getScriptProperties();
    var storedId = properties.getProperty(propertyName);
    if (storedId) {
      try {
        return DriveApp.getFolderById(storedId);
      } catch {
        properties.deleteProperty(propertyName);
      }
    }
    var matches = parent.getFoldersByName(folderName);
    var folder = matches.hasNext() ? matches.next() : parent.createFolder(folderName);
    properties.setProperty(propertyName, folder.getId());
    return folder;
  },

  ensureSheet: function (spreadsheet, name, headers, hidden) {
    var sheet = spreadsheet.getSheetByName(name) || spreadsheet.insertSheet(name);
    var current = sheet.getRange(1, 1, 1, Math.max(1, headers.length)).getValues()[0];
    if (current.every(function (value) { return value === ""; })) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      sheet.setFrozenRows(1);
    } else if (current.slice(0, headers.length).join("\u001f") !== headers.join("\u001f")) {
      throw new Error("PROJECT_SHEET_SCHEMA_MISMATCH: " + name);
    }
    if (hidden) sheet.hideSheet();
    return sheet;
  },

  booleanValue: function (value, code) {
    var normalized = String(value === "" ? "true" : value).toLowerCase();
    if (["true", "false"].indexOf(normalized) === -1) throw new Error(code);
    return normalized === "true";
  },

  sheetById: function (spreadsheet, sheetId) {
    if (sheetId === null || sheetId === undefined || sheetId === "") return null;
    return spreadsheet.getSheets().find(function (sheet) { return sheet.getSheetId && sheet.getSheetId() === Number(sheetId); }) || null;
  },

  // A caller that has already validated the routing configuration may pass it to avoid a reread.
  installedAccounts: function (spreadsheet, includeDisabled, routingConfiguration) {
    var configSheet = spreadsheet.getSheetByName(BT.Config.configSheet);
    if (!configSheet || !configSheet.getLastRow()) {
      var environment = BT.Util.getScriptProperties().getProperty(BT.Config.environmentProperty);
      if (environment === BT.Config.productionEnvironment) throw new Error("ROUTING_CONFIG_REQUIRED");
      return BT.SourceRegistry.allAccounts().map(function (registered) {
        return { accountId: registered.accountId, stableLedgerKey: registered.stableLedgerKey,
          destinationTab: registered.destinationTab, installedSheetId: null, enabled: true,
          sheet: spreadsheet.getSheetByName(registered.destinationTab) };
      }).filter(function (account) { return includeDisabled || account.enabled; });
    }
    var configuration = routingConfiguration || BT.Setup.routingConfiguration(spreadsheet);
    return BT.SourceRegistry.allAccounts().map(function (registered) {
      var configured = configuration.accounts[registered.accountId];
      var sheet = BT.Setup.sheetById(spreadsheet, configured.installedSheetId) || spreadsheet.getSheetByName(configured.destinationTab);
      if (configured.installedSheetId && !sheet) throw new Error("INSTALLED_LEDGER_MISSING: " + registered.accountId);
      if (sheet && configured.installedSheetId && sheet.getName() !== configured.destinationTab) throw new Error("LEDGER_RENAME_REQUIRES_SETUP: " + registered.accountId);
      return {
        accountId: registered.accountId, stableLedgerKey: registered.stableLedgerKey,
        destinationTab: configured.destinationTab, installedSheetId: configured.installedSheetId,
        enabled: configured.enabled, sheet: sheet
      };
    }).filter(function (account) { return includeDisabled || account.enabled; });
  },

  enabledLedgerAccounts: function (spreadsheet, routingConfiguration) {
    return BT.Setup.installedAccounts(spreadsheet, false, routingConfiguration);
  },

  // Ledger sheet names are compared case-insensitively, ignoring spaces, underscores, and hyphens,
  // so "Sample Ledger A", "sample ledger a", and "sample_ledger-a" are the same ledger name.
  normalizeSheetName: function (name) {
    return String(name || "").toLowerCase().replace(/[\s_-]+/g, "");
  },

  // Finds a ledger's sheet: an exact name wins; otherwise exactly one normalized-equivalent sheet.
  // More than one normalized match is ambiguous and never guessed. No edit-distance matching.
  resolveLedgerSheet: function (spreadsheet, name) {
    var exact = spreadsheet.getSheetByName(name);
    if (exact) return { sheet: exact, match: "EXACT", issue: null };
    var key = BT.Setup.normalizeSheetName(name);
    var matches = spreadsheet.getSheets().filter(function (sheet) { return BT.Setup.normalizeSheetName(sheet.getName()) === key; });
    if (matches.length > 1) return { sheet: null, match: null, issue: "AMBIGUOUS_LEDGER_SHEET" };
    return { sheet: matches[0] || null, match: matches.length ? "NORMALIZED" : null, issue: null };
  },

  // Null when the sheet's headers are a supported ledger for the account; otherwise the reason.
  ledgerSchemaIssue: function (sheet, accountId) {
    try {
      var headerRow = BT.Schema.ledgerHeaderRow(sheet, accountId);
      var headers = sheet.getRange(headerRow, 1, 1, Math.max(1, sheet.getLastColumn())).getValues()[0].map(String);
      return BT.HealthAudit.adapterForSheet(sheet.getName(), headers, accountId) ? null : "INCOMPATIBLE_DEFAULT_LEDGER";
    } catch (error) {
      return BT.Util.safeError(error);
    }
  },

  // Binds existing Config accounts whose Destination Tab has no exact sheet to a normalized-
  // equivalent one, recording the sheet's actual name so the next Setup matches it exactly.
  // Only enabled accounts are rebound; a disabled row is left exactly as it is (no rename, no
  // adoption, no enable) until it is re-enabled manually. The match must be unique, a supported
  // ledger schema, and not already another enabled account's sheet. An account whose match fails
  // any of those is returned as unresolved, so Setup rejects that ledger rather than creating a
  // replacement sheet beside it.
  reconcileLedgerSheets: function (spreadsheet, configuration) {
    var issues = [];
    var unresolved = {};
    var owners = {};
    Object.keys(configuration.accounts).forEach(function (accountId) {
      var account = configuration.accounts[accountId];
      if (account.enabled && spreadsheet.getSheetByName(account.destinationTab)) owners[account.destinationTab] = accountId;
    });
    BT.SourceRegistry.allAccounts().forEach(function (registered) {
      var account = configuration.accounts[registered.accountId];
      if (!account || !account.enabled || spreadsheet.getSheetByName(account.destinationTab)) return;
      var resolved = BT.Setup.resolveLedgerSheet(spreadsheet, account.destinationTab);
      var name = resolved.sheet ? resolved.sheet.getName() : account.destinationTab;
      var reason = resolved.issue;
      if (!reason && resolved.sheet && owners[name] && owners[name] !== registered.accountId) reason = "LEDGER_SHEET_ALREADY_ASSIGNED";
      if (!reason && resolved.sheet) reason = BT.Setup.ledgerSchemaIssue(resolved.sheet, registered.accountId);
      if (reason) {
        issues.push({ code: "LEDGER_NOT_ADOPTED", target: name + " (" + reason + ")" });
        unresolved[registered.accountId] = reason;
        return;
      }
      if (!resolved.sheet) return;
      account.destinationTab = name;
      owners[name] = registered.accountId;
    });
    return { issues: issues, unresolved: unresolved };
  },

  tableRows: function (values, marker, expectedHeaders) {
    var horizontalColumn = (values[0] || []).findIndex(function (value) { return String(value || "").trim() === marker; });
    if (horizontalColumn !== -1) {
      var horizontalHeaderRow = 1;
      while (horizontalHeaderRow < values.length && !(values[horizontalHeaderRow] || []).slice(horizontalColumn, horizontalColumn + expectedHeaders.length).some(function (value) {
        return String(value || "").trim() !== "";
      })) horizontalHeaderRow += 1;
      var horizontalHeaders = (values[horizontalHeaderRow] || []).slice(horizontalColumn, horizontalColumn + expectedHeaders.length).map(String);
      if (horizontalHeaders.join("\u001f") !== expectedHeaders.join("\u001f")) throw new Error("PROJECT_CONFIG_SECTION_SCHEMA_MISMATCH: " + marker);
      var horizontalRows = [];
      for (var current = horizontalHeaderRow + 1; current < values.length; current += 1) {
        var cells = values[current].slice(horizontalColumn, horizontalColumn + expectedHeaders.length);
        if (!cells.some(function (value) { return String(value || "").trim() !== ""; })) break;
        horizontalRows.push(cells);
      }
      return horizontalRows;
    }
    var markerIndex = values.findIndex(function (row) { return String(row[0] || "").trim() === marker; });
    if (markerIndex === -1) throw new Error("PROJECT_CONFIG_SECTION_MISSING: " + marker);
    var headers = (values[markerIndex + 1] || []).slice(0, expectedHeaders.length).map(function (value) { return String(value || "").trim(); });
    if (headers.join("\u001f") !== expectedHeaders.join("\u001f")) throw new Error("PROJECT_CONFIG_SECTION_SCHEMA_MISMATCH: " + marker);
    var rows = [];
    for (var index = markerIndex + 2; index < values.length; index += 1) {
      var row = values[index].slice(0, expectedHeaders.length);
      if (!row.some(function (value) { return String(value || "").trim() !== ""; })) break;
      rows.push(row);
    }
    return rows;
  },

  validateConfig: function (sheet) {
    return BT.Setup.validateConfigValues(sheet.getDataRange().getValues());
  },

  validateConfigValues: function (values) {
    if (String(values[0] && values[0][0] || "").trim() === "Adapter") throw new Error("LEGACY_CONFIG_SCHEMA_UNSUPPORTED");
    var accountRows = BT.Setup.tableRows(values, BT.Setup.configSections.accounts, BT.Setup.accountHeaders);
    var sourceFormatRows = BT.Setup.tableRows(values, BT.Setup.configSections.sourceFormats, BT.Setup.sourceFormatHeaders);
    var ruleRows = BT.Setup.tableRows(values, BT.Setup.configSections.rules, BT.Setup.ruleHeaders);
    var aliasRows = BT.Setup.headerAliasRows(values);
    var configuration = { accounts: {}, sourceFormats: {}, rules: [], headerAliases: [] };

    accountRows.forEach(function (row) {
      var accountId = String(row[0] || "").trim();
      var registered = BT.SourceRegistry.accountById(accountId);
      if (!registered) throw new Error("INVALID_CONFIG_ACCOUNT");
      if (configuration.accounts[accountId]) throw new Error("DUPLICATE_CONFIG_ACCOUNT");
      configuration.accounts[accountId] = BT.Setup.accountEntry(registered, row);
    });
    BT.SourceRegistry.allAccounts().forEach(function (account) {
      if (!configuration.accounts[account.accountId]) throw new Error("MISSING_CONFIG_ACCOUNT");
    });
    var destinations = {};
    Object.keys(configuration.accounts).forEach(function (accountId) {
      var entry = configuration.accounts[accountId];
      if (!entry.enabled) return;
      var key = entry.destinationTab.toLowerCase();
      if (destinations[key]) throw new Error("DUPLICATE_CONFIG_DESTINATION");
      destinations[key] = accountId;
    });

    sourceFormatRows.forEach(function (row) {
      var sourceFormatId = String(row[0] || "").trim();
      var registered = BT.SourceRegistry.bySourceFormatId(sourceFormatId);
      if (!registered) throw new Error("INVALID_CONFIG_SOURCE_FORMAT");
      if (configuration.sourceFormats[sourceFormatId]) throw new Error("DUPLICATE_CONFIG_SOURCE_FORMAT");
      if (String(row[1] || "").trim() !== registered.accountId || String(row[2] || "").trim() !== registered.formatDescription || String(row[3] || "").trim() !== registered.dataThroughField || String(row[4] || "").trim() !== registered.identityStrategy) throw new Error("INVALID_CONFIG_SOURCE_FORMAT_DEFINITION");
      configuration.sourceFormats[sourceFormatId] = { enabled: BT.Setup.booleanValue(row[5], "INVALID_CONFIG_SOURCE_FORMAT_ENABLED") };
    });
    BT.SourceRegistry.all().forEach(function (format) {
      if (!configuration.sourceFormats[format.sourceFormatId]) throw new Error("MISSING_CONFIG_SOURCE_FORMAT");
      if (!configuration.accounts[format.accountId]) throw new Error("INVALID_CONFIG_SOURCE_FORMAT_ACCOUNT");
    });

    var exactRules = {};
    var evidenceOwners = {};
    ruleRows.forEach(function (row) {
      var sourceFormatId = String(row[0] || "").trim();
      var evidenceType = String(row[1] || "").trim().toUpperCase();
      var evidenceValue = String(row[2] || "").trim();
      var enabled = BT.Setup.booleanValue(row[3], "INVALID_CONFIG_RULE_ENABLED");
      if (!configuration.sourceFormats[sourceFormatId]) throw new Error("INVALID_CONFIG_RULE_SOURCE_FORMAT");
      if (["ACCOUNT_LAST4", "FILENAME_CONTAINS"].indexOf(evidenceType) === -1) throw new Error("INVALID_CONFIG_EVIDENCE_TYPE");
      if (!evidenceValue) throw new Error("INVALID_CONFIG_EVIDENCE_VALUE");
      if (/[|,]/.test(evidenceValue)) throw new Error("INVALID_CONFIG_EVIDENCE_LIST");
      if (evidenceType === "ACCOUNT_LAST4" && !(/^(?:\d{4}|\d{1,2}-\d{1,2})$/.test(evidenceValue) && evidenceValue.length === 4)) throw new Error("INVALID_CONFIG_LAST4");
      if (evidenceType === "FILENAME_CONTAINS" && BT.Sanitizer.containsProhibited(evidenceValue)) throw new Error("INVALID_CONFIG_PRIVATE_IDENTIFIER");
      var exactKey = [sourceFormatId, evidenceType, evidenceValue.toLowerCase()].join("\u001f");
      if (exactRules[exactKey]) throw new Error("DUPLICATE_CONFIG_RULE");
      exactRules[exactKey] = true;
      var evidenceKey = [evidenceType, evidenceValue.toLowerCase()].join("\u001f");
      var registeredFormat = BT.SourceRegistry.bySourceFormatId(sourceFormatId);
      var effectiveEnabled = enabled && configuration.sourceFormats[sourceFormatId].enabled && configuration.accounts[registeredFormat.accountId].enabled;
      if (effectiveEnabled && evidenceOwners[evidenceKey] && evidenceOwners[evidenceKey] !== sourceFormatId) throw new Error(evidenceType === "ACCOUNT_LAST4" ? "AMBIGUOUS_CONFIG_LAST4" : "CONFLICTING_CONFIG_RULE");
      if (effectiveEnabled) evidenceOwners[evidenceKey] = sourceFormatId;
      configuration.rules.push({ sourceFormatId: sourceFormatId, evidenceType: evidenceType, evidenceValue: evidenceValue, enabled: enabled });
    });

    var aliasKeys = {};
    aliasRows.forEach(function (row) {
      var entry = BT.Setup.headerAliasEntry(row);
      var key = [entry.sourceFormatId, BT.CsvParser.normalizeHeader(entry.alternateHeader)].join("\u001f");
      if (aliasKeys[key]) throw new Error("DUPLICATE_CONFIG_HEADER_ALIAS");
      aliasKeys[key] = true;
      configuration.headerAliases.push(entry);
    });
    return configuration;
  },

  // The Header Aliases section is optional: a Config written before it existed has no aliases.
  headerAliasRows: function (values) {
    var marker = BT.Setup.configSections.headerAliases;
    var present = (values[0] || []).some(function (value) { return String(value || "").trim() === marker; }) ||
      values.some(function (row) { return String(row[0] || "").trim() === marker; });
    return present ? BT.Setup.tableRows(values, marker, BT.Setup.headerAliasHeaders) : [];
  },

  // One Header Aliases row: an alternate CSV header that means exactly what one of a registered
  // format's mapped headers means. It never changes a mapping, identity, or ledger column, so it
  // must not name any header the format or its ledger already recognizes.
  headerAliasEntry: function (row) {
    var normalize = BT.CsvParser.normalizeHeader;
    var sourceFormatId = String(row[0] || "").trim();
    var alternateHeader = String(row[2] || "").trim();
    var enabled = BT.Setup.booleanValue(row[3], "INVALID_CONFIG_HEADER_ALIAS_ENABLED");
    var format = BT.SourceRegistry.bySourceFormatId(sourceFormatId);
    if (!format) throw new Error("INVALID_CONFIG_HEADER_ALIAS_SOURCE_FORMAT");
    var expectedHeader = Object.keys(format.mapping).find(function (header) { return normalize(header) === normalize(row[1] || ""); });
    if (!expectedHeader) throw new Error("INVALID_CONFIG_HEADER_ALIAS_EXPECTED");
    if (!alternateHeader || /[|,]/.test(alternateHeader) || BT.Sanitizer.containsProhibited(alternateHeader)) throw new Error("INVALID_CONFIG_HEADER_ALIAS_VALUE");
    var recognized = Object.keys(format.mapping)
      .concat([].concat.apply([], Object.keys(format.headerAliases).map(function (header) { return format.headerAliases[header]; })))
      .concat([].concat.apply([], format.acceptedHeaders.map(function (headers) { return Array.from(headers); })))
      .concat(BT.Schema.recognizedHeadersForAccount(format.accountId));
    if (recognized.some(function (header) { return normalize(header) === normalize(alternateHeader); })) throw new Error("CONFLICTING_CONFIG_HEADER_ALIAS");
    return { sourceFormatId: sourceFormatId, expectedHeader: expectedHeader, alternateHeader: alternateHeader, enabled: enabled };
  },

  // One Accounts row: Account ID, Destination Workbook, Destination Tab, Enabled. The stable ledger
  // key is code-owned and the ledger is bound by its destination tab name.
  accountEntry: function (registered, row) {
    var destinationWorkbook = String(row[1] || "").trim();
    var destinationTab = String(row[2] || "").trim();
    if (destinationWorkbook !== registered.destinationWorkbook) throw new Error("INVALID_CONFIG_DESTINATION_WORKBOOK");
    if (!destinationTab || destinationTab.length > 100 || destinationTab[0] === "_") throw new Error("INVALID_CONFIG_DESTINATION");
    return { stableLedgerKey: registered.stableLedgerKey, destinationTab: destinationTab, installedSheetId: null,
      enabled: BT.Setup.booleanValue(row[3], "INVALID_CONFIG_ACCOUNT_ENABLED") };
  },

  optionalTableRows: function (values, marker, expectedHeaders) {
    try {
      return BT.Setup.tableRows(values, marker, expectedHeaders);
    } catch {
      return null;
    }
  },

  // Reads the user-owned configuration from an existing Config sheet. Code-owned columns (format
  // definitions, guide) are ignored here and regenerated from source; invalid user-owned values
  // still fail closed. Returns null when the Accounts section cannot be recognized at all.
  extractConfiguration: function (values) {
    if (String(values[0] && values[0][0] || "").trim() === "Adapter") return null;
    var accountRows = BT.Setup.optionalTableRows(values, BT.Setup.configSections.accounts, BT.Setup.accountHeaders);
    if (!accountRows) return null;
    var accounts = {};
    accountRows.forEach(function (row) {
      var registered = BT.SourceRegistry.accountById(String(row[0] || "").trim());
      if (!registered) return;
      if (accounts[registered.accountId]) throw new Error("DUPLICATE_CONFIG_ACCOUNT");
      accounts[registered.accountId] = BT.Setup.accountEntry(registered, row);
    });
    var sourceFormats = {};
    (BT.Setup.optionalTableRows(values, BT.Setup.configSections.sourceFormats, BT.Setup.sourceFormatHeaders) || []).forEach(function (row) {
      var format = BT.SourceRegistry.bySourceFormatId(String(row[0] || "").trim());
      if (!format) return;
      if (sourceFormats[format.sourceFormatId]) throw new Error("DUPLICATE_CONFIG_SOURCE_FORMAT");
      sourceFormats[format.sourceFormatId] = { enabled: BT.Setup.booleanValue(row[5], "INVALID_CONFIG_SOURCE_FORMAT_ENABLED") };
    });
    var ruleRows = BT.Setup.optionalTableRows(values, BT.Setup.configSections.rules, BT.Setup.ruleHeaders);
    var rules = ruleRows ? ruleRows.map(function (row) {
      return { sourceFormatId: String(row[0] || "").trim(), evidenceType: String(row[1] || "").trim().toUpperCase(),
        evidenceValue: String(row[2] || "").trim(), enabled: BT.Setup.booleanValue(row[3], "INVALID_CONFIG_RULE_ENABLED") };
    }) : BT.SourceRegistry.defaultDetectionRules();
    var headerAliases = BT.Setup.headerAliasRows(values).map(function (row) {
      return { sourceFormatId: String(row[0] || "").trim(), expectedHeader: String(row[1] || "").trim(),
        alternateHeader: String(row[2] || "").trim(), enabled: BT.Setup.booleanValue(row[3], "INVALID_CONFIG_HEADER_ALIAS_ENABLED") };
    });
    return { accounts: accounts, sourceFormats: sourceFormats, rules: rules, headerAliases: headerAliases };
  },

  configRows: function () {
    var rows = [
      ["Budget Tracker Routing Configuration"],
      ["This configuration controls how imported financial files are identified and where they are written. Each detection-rule row represents one rule; multiple rows may reference the same source format."],
      ["Routine edits: enable/disable known accounts, formats, or rules; add one FILENAME_CONTAINS or ACCOUNT_LAST4 rule per row. Store last four only, never a full account number."],
      ["Change carefully: destination, source-format, parsing, identity, and Data Through fields affect matching, deduplication, or writes and must continue to match the code-reviewed registry."],
      ["Detection priority: source structure/header evidence first, account last-four evidence when necessary, and filename evidence only as fallback. Ambiguity is rejected, never guessed."],
      [], [],
      ["Column Guide"],
      ["Column", "Purpose", "Example", "Routine Editing", "Constraints"],
      ["Account ID", "Stable logical financial-account identifier", "sample_account", "No", "Must match the registered account"],
      ["Destination Tab", "Ledger tab inside the destination workbook", "Sample Ledger", "Yes", "Must be unique and not project-reserved"],
      ["Destination Workbook", "Workbook that holds the ledger tab", "Sample Workbook", "No", "Must match the registered account"],
      ["Source Format ID", "Stable parser/export-format identifier", "sample_csv", "No", "Must match a registered source format"],
      ["Format Description", "Human-readable export format", "Example transaction CSV", "No", "Code-reviewed reference value"],
      ["Data Through Field", "Mapped field used for freshness", "transaction_date", "No", "Changing it changes ledger metadata"],
      ["Identity Strategy", "Summary of deduplication identity", "STRONG transaction_id; WEAK fallback", "No", "Changing identity requires code and migration review"],
      ["Evidence Type", "How this individual detection rule matches", "FILENAME_CONTAINS", "Yes, carefully", "ACCOUNT_LAST4 or FILENAME_CONTAINS"],
      ["Evidence Value", "One last four or one filename substring", "sample", "Yes, carefully", "One value per row; no lists or full account numbers"],
      ["Enabled", "Activates an account, format, or rule", "TRUE", "Yes", "TRUE or FALSE"],
      [], [], [BT.Setup.configSections.accounts], BT.Setup.accountHeaders.slice()
    ];
    BT.SourceRegistry.allAccounts().forEach(function (account) { rows.push([account.accountId, account.destinationWorkbook, account.destinationTab, true]); });
    rows.push([], [], [BT.Setup.configSections.sourceFormats], BT.Setup.sourceFormatHeaders.slice());
    BT.SourceRegistry.all().forEach(function (format) { rows.push([format.sourceFormatId, format.accountId, format.formatDescription, format.dataThroughField, format.identityStrategy, true]); });
    rows.push([], [], [BT.Setup.configSections.rules], BT.Setup.ruleHeaders.slice());
    BT.SourceRegistry.defaultDetectionRules().forEach(function (rule) { rows.push([rule.sourceFormatId, rule.evidenceType, rule.evidenceValue, rule.enabled]); });
    return rows;
  },

  // Builds a title / blank spacer / header / body grid for side-by-side project tables. Sections
  // carry 1-based start columns; the grid begins at firstColumn and is width columns wide.
  sectionGrid: function (sections, firstColumn, width) {
    var height = 3 + Math.max.apply(null, [0].concat(sections.map(function (section) { return section.body.length; })));
    var rows = Array.from({ length: height }, function () { return Array(width).fill(""); });
    sections.forEach(function (section) {
      var column = section.start - firstColumn;
      rows[0][column] = section.title;
      section.headers.forEach(function (header, index) { rows[2][column + index] = header; });
      section.body.forEach(function (entry, row) {
        entry.forEach(function (value, index) { rows[row + 3][column + index] = value; });
      });
    });
    return rows;
  },

  configGuideRows: function () {
    return [
      ["Enabled", "Account, format, and rule switches must all be TRUE for that rule to apply"],
      ["ACCOUNT_LAST4", "One final four-character account suffix per rule, including 11-1"],
      ["FILENAME_CONTAINS", "One filename substring per rule; used after account evidence"],
      ["New accounts", "Parser mappings and destination registration require a code change"],
      ["Header Aliases", "One renamed CSV header per row for a registered format; only when the data means exactly the same thing"]
    ];
  },

  configTables: function (configuration) {
    var config = configuration || { accounts: {}, sourceFormats: {}, rules: BT.SourceRegistry.defaultDetectionRules() };
    var accounts = BT.SourceRegistry.allAccounts().map(function (entry) {
      var installed = config.accounts[entry.accountId];
      return [entry.accountId, entry.destinationWorkbook, installed && installed.destinationTab || entry.destinationTab,
        installed ? installed.enabled : true];
    });
    var formats = BT.SourceRegistry.all().map(function (entry) {
      return [entry.sourceFormatId, entry.accountId, entry.formatDescription, entry.dataThroughField,
        entry.identityStrategy, config.sourceFormats[entry.sourceFormatId] ? config.sourceFormats[entry.sourceFormatId].enabled : true];
    });
    var rules = config.rules.map(function (entry) {
      return [entry.sourceFormatId, entry.evidenceType, entry.evidenceValue, entry.enabled];
    });
    var aliases = (config.headerAliases || []).map(function (entry) {
      return [entry.sourceFormatId, entry.expectedHeader, entry.alternateHeader, entry.enabled];
    });
    var bodies = { accounts: accounts, sourceFormats: formats, rules: rules, guide: BT.Setup.configGuideRows(), headerAliases: aliases };
    return Object.keys(bodies).map(function (key) {
      var definition = BT.Tables.definition(key);
      return { key: key, start: definition.startColumn, title: definition.title, headers: definition.headers, body: bodies[key] };
    });
  },

  configWidth: 28,

  horizontalRows: function (configuration) {
    return BT.Setup.sectionGrid(BT.Setup.configTables(configuration), 1, BT.Setup.configWidth);
  },

  reformatConfig: function (sheet) {
    var configuration = BT.Setup.validateConfig(sheet);
    if (sheet.getDataRange().getFormulas().some(function (row) { return row.some(Boolean); })) throw new Error("PROJECT_CONFIG_FORMULA_UNSUPPORTED");
    var rows = BT.Setup.horizontalRows(configuration);
    sheet.clearContents();
    sheet.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
    sheet.setFrozenRows(3);
    BT.Setup.validateConfig(sheet);
  },

  seedConfig: function (sheet) {
    if (sheet.getLastRow() > 0) {
      var first = sheet.getRange(1, 1, 1, Math.max(1, sheet.getLastColumn())).getValues()[0];
      if (first.some(function (value) { return String(value || "").trim() !== ""; })) {
        BT.Setup.validateConfig(sheet);
        return 0;
      }
    }
    var rows = BT.Setup.horizontalRows();
    var width = rows.reduce(function (maximum, row) { return Math.max(maximum, row.length); }, 1);
    var rectangular = rows.map(function (row) {
      var padded = row.slice();
      while (padded.length < width) padded.push("");
      return padded;
    });
    sheet.getRange(1, 1, rectangular.length, width).setValues(rectangular);
    sheet.setFrozenRows(3);
    BT.Setup.validateConfig(sheet);
    return BT.SourceRegistry.allAccounts().length + BT.SourceRegistry.all().length + BT.SourceRegistry.defaultDetectionRules().length;
  },

  configSpacing: function (sheet) {
    if (!sheet || !sheet.getLastRow()) return [];
    var values = sheet.getDataRange().getValues();
    var markers = ["Column Guide", BT.Setup.configSections.accounts, BT.Setup.configSections.sourceFormats, BT.Setup.configSections.rules];
    return markers.map(function (marker) {
      var index = values.findIndex(function (row) { return row[0] === marker; });
      if (index === -1) throw new Error("PROJECT_CONFIG_SECTION_MISSING: " + marker);
      var blanks = 0;
      for (var previous = index - 1; previous >= 0 && blanks < 2; previous -= 1) {
        if (values[previous].some(function (value) { return value !== ""; })) break;
        blanks += 1;
      }
      return { row: index + 1, missing: 2 - blanks };
    }).filter(function (section) { return section.missing > 0; });
  },

  ensureConfigSpacing: function (sheet) {
    var changes = BT.Setup.configSpacing(sheet);
    if (!changes.length) return;
    var before = sheet.getDataRange().getValues().filter(function (row) { return row.some(function (value) { return value !== ""; }); });
    if (sheet.getDataRange().getFormulas().some(function (row) { return row.some(Boolean); })) throw new Error("PROJECT_CONFIG_FORMULA_UNSUPPORTED");
    changes.reverse().forEach(function (section) {
      sheet.insertRowsBefore(section.row, section.missing);
    });
    var after = sheet.getDataRange().getValues().filter(function (row) { return row.some(function (value) { return value !== ""; }); });
    if (JSON.stringify(before) !== JSON.stringify(after)) throw new Error("PROJECT_CONFIG_SPACING_MISMATCH");
    BT.Setup.validateConfig(sheet);
  },

  formatConfig: function (sheet) {
    if (sheet.getRange(1, 1, 1, 1).getValues()[0][0] === BT.Setup.configSections.accounts) {
      BT.Setup.configTables().forEach(function (section) {
        sheet.getRange(1, section.start, 1, 1).setFontWeight("bold");
        sheet.getRange(3, section.start, 1, section.headers.length).setFontWeight("bold").setBorder(null, null, true, null, null, null);
      });
      [205, 180, 210, 95].forEach(function (width, index) { sheet.setColumnWidth(index + 1, width); });
      sheet.setFrozenRows(3);
      return;
    }
    var values = sheet.getDataRange().getValues();
    [205, 370, 270, 155, 355, 95].forEach(function (width, index) { sheet.setColumnWidth(index + 1, width); });
    var guide = values.findIndex(function (row) { return row[0] === "Column Guide"; });
    if (guide !== -1) sheet.getRange(guide + 1, 1, values.length - guide, Math.min(6, sheet.getLastColumn())).setWrap(true);
    ["Budget Tracker Routing Configuration", "Column Guide", BT.Setup.configSections.accounts,
      BT.Setup.configSections.sourceFormats, BT.Setup.configSections.rules].forEach(function (marker) {
      var index = values.findIndex(function (row) { return row[0] === marker; });
      if (index !== -1) sheet.getRange(index + 1, 1, 1, Math.min(6, sheet.getLastColumn())).setFontWeight("bold").setBorder(null, null, true, null, null, null);
      if (index !== -1 && index + 1 < values.length && marker !== "Budget Tracker Routing Configuration") {
        sheet.getRange(index + 2, 1, 1, values[index + 1].length).setFontWeight("bold").setBorder(null, null, true, null, null, null);
      }
    });
  },

  migrateLegacyConfig: function (sheet) {
    var values = sheet.getDataRange().getValues();
    var expected = ["Adapter", "Target Sheet", "Account Alias", "Last Four", "Filename Evidence", "Enabled"];
    if (values[0].slice(0, 6).join("\u001f") !== expected.join("\u001f")) throw new Error("LEGACY_CONFIG_SCHEMA_UNSUPPORTED");
    var legacy = {};
    values.slice(1).forEach(function (row) {
      if (!row.some(function (value) { return String(value || "").trim() !== ""; })) return;
      var id = String(row[0] || "").trim();
      var format = BT.SourceRegistry.bySourceFormatId(id);
      if (!format || legacy[id] || String(row[1] || "").trim() !== format.destinationTab) throw new Error("LEGACY_CONFIG_REVIEW_REQUIRED");
      if (String(row[2] || "").trim()) throw new Error("LEGACY_ALIAS_REQUIRES_REVIEW");
      var last4 = String(row[3] || "").trim();
      if (last4 && !/^\d{4}$/.test(last4)) throw new Error("INVALID_CONFIG_LAST4");
      var filename = String(row[4] || "").trim().split("|").map(function (item) { return item.trim(); }).filter(Boolean);
      if (filename.some(BT.Sanitizer.containsProhibited)) throw new Error("INVALID_CONFIG_PRIVATE_IDENTIFIER");
      legacy[id] = { last4: last4, filenames: filename, enabled: BT.Setup.booleanValue(row[5], "INVALID_CONFIG_ENABLED") };
    });
    if (Object.keys(legacy).length !== BT.SourceRegistry.all().length) throw new Error("LEGACY_CONFIG_REVIEW_REQUIRED");
    var rows = BT.Setup.configRows();
    var sourceHeader = rows.findIndex(function (row) { return row[0] === BT.Setup.configSections.sourceFormats; });
    for (var index = sourceHeader + 2; index < rows.length && rows[index][0]; index += 1) {
      rows[index][5] = legacy[rows[index][0]].enabled;
    }
    var existingRules = {};
    var owners = {};
    rows.forEach(function (row) {
      if (row[1] !== "FILENAME_CONTAINS" && row[1] !== "ACCOUNT_LAST4") return;
      existingRules[[row[0], row[1], row[2]].join("\u001f")] = true;
      owners[[row[1], String(row[2]).toLowerCase()].join("\u001f")] = row[0];
    });
    Object.keys(legacy).forEach(function (id) {
      var evidence = legacy[id];
      var rules = evidence.filenames.map(function (value) { return [id, "FILENAME_CONTAINS", value, true]; });
      if (evidence.last4) rules.push([id, "ACCOUNT_LAST4", evidence.last4, true]);
      rules.forEach(function (rule) {
        var key = [rule[0], rule[1], rule[2]].join("\u001f");
        var evidenceKey = [rule[1], String(rule[2]).toLowerCase()].join("\u001f");
        if (BT.SourceRegistry.legacyMigrationSkipped(rule[0], rule[1], rule[2])) return;
        if (owners[evidenceKey] && owners[evidenceKey] !== rule[0]) throw new Error("LEGACY_CONFIG_REVIEW_REQUIRED");
        if (!existingRules[key]) {
          rows.push(rule);
          existingRules[key] = true; owners[evidenceKey] = rule[0];
        }
      });
    });
    var width = rows.reduce(function (maximum, row) { return Math.max(maximum, row.length); }, 1);
    sheet.clearContents();
    sheet.getRange(1, 1, rows.length, width).setValues(rows.map(function (row) {
      var padded = row.slice();
      while (padded.length < width) padded.push("");
      return padded;
    }));
    sheet.setFrozenRows(5);
    BT.Setup.validateConfig(sheet);
    return rows.length;
  },

  isLegacyLog: function (sheet) {
    if (!sheet || sheet.getLastRow() < 1) return false;
    var header = sheet.getRange(1, 1, 1, BT.Setup.legacyLogHeaders.length).getValues()[0];
    return header.join("\u001f") === BT.Setup.legacyLogHeaders.join("\u001f");
  },

  migrateLegacyLog: function (sheet) {
    if (!BT.Setup.isLegacyLog(sheet) || sheet.getLastColumn() > BT.Setup.legacyLogHeaders.length) throw new Error("LEGACY_LOG_REVIEW_REQUIRED");
    var rows = sheet.getDataRange().getValues();
    var migrated = [BT.Setup.logHeaders.slice()];
    rows.slice(1).forEach(function (row) {
      var format = BT.SourceRegistry.bySourceFormatId(String(row[4] || "").trim());
      migrated.push([
        row[0], row[1], row[2], row[3], format ? format.accountId : "", row[4], row[5],
        row[6], row[7], row[8], row[9], row[10]
      ]);
    });
    sheet.getRange(1, 1, migrated.length, BT.Setup.logHeaders.length).setValues(migrated);
    return migrated.length - 1;
  },

  routingConfiguration: function (spreadsheet) {
    var sheet = spreadsheet.getSheetByName(BT.Config.configSheet);
    if (!sheet || sheet.getLastRow() < 1) throw new Error("ROUTING_CONFIG_REQUIRED");
    return BT.Setup.validateConfig(sheet);
  },

  rowsAt: function (sheet, column, headers) {
    if (!sheet) return null;
    var rowCount = Math.min(Math.max(1, sheet.getLastRow()), 10);
    var candidates = sheet.getRange(1, column, rowCount, headers.length).getValues();
    var expected = headers.join("\u001f");
    var headerOffset = candidates.findIndex(function (row) { return row.map(String).join("\u001f") === expected; });
    if (headerOffset === -1) return null;
    var rows = [headers.slice()];
    if (sheet.getLastRow() > headerOffset + 1) {
      var body = sheet.getRange(headerOffset + 2, column, sheet.getLastRow() - headerOffset - 1, headers.length).getValues();
      for (var index = 0; index < body.length && body[index][0] !== ""; index += 1) rows.push(body[index]);
    }
    return rows;
  },

  migrateReviewRows: function (rows) {
    if (!rows) return [BT.Tables.reviewHeaders.slice()];
    if (rows[0].join("\u001f") !== BT.Tables.reviewHeaders.join("\u001f")) throw new Error("PROJECT_TABLE_SCHEMA_MISMATCH: " + BT.Config.reviewSheet);
    return rows;
  },

  projectRows: function (spreadsheet, status, sourceName, oldColumn, newColumn, headers, alternateHeaders) {
    var source = spreadsheet.getSheetByName(sourceName);
    if (source) {
      var sourceRows = source.getDataRange().getValues();
      if (sourceRows[0].slice(0, headers.length).join("\u001f") === headers.join("\u001f")) return sourceRows.map(function (row) { return row.slice(0, headers.length); });
      if (alternateHeaders && sourceRows[0].slice(0, alternateHeaders.length).join("\u001f") === alternateHeaders.join("\u001f")) return sourceRows.map(function (row) { return row.slice(0, alternateHeaders.length); });
      throw new Error("PROJECT_SHEET_SCHEMA_MISMATCH: " + sourceName);
    }
    return BT.Setup.rowsAt(status, newColumn, headers) ||
      (oldColumn !== newColumn && BT.Setup.rowsAt(status, oldColumn, headers)) ||
      (alternateHeaders && BT.Setup.rowsAt(status, oldColumn, alternateHeaders)) || [headers.slice()];
  },

  migrateProjectTables: function (spreadsheet, status) {
    var currentHistory = BT.Setup.rowsAt(status, BT.Reporting.tableColumns.history, BT.Tables.historyHeaders);
    var currentReview = BT.Setup.rowsAt(status, BT.Reporting.tableColumns.review, BT.Tables.reviewHeaders);
    var currentLog = BT.Setup.rowsAt(status, BT.Reporting.tableColumns.log, BT.Setup.logHeaders);
    var hasSeparateTables = [BT.Config.historySheet, BT.Config.reviewSheet, BT.Config.logSheet].some(function (name) {
      return spreadsheet.getSheetByName(name);
    });
    if (!hasSeparateTables && currentHistory && currentReview && currentLog) {
      ["history", "review", "log"].forEach(function (key) { BT.Tables.ensure(spreadsheet, key); });
      return { history: currentHistory.length - 1, review: currentReview.length - 1, log: currentLog.length - 1 };
    }
    var history = BT.Setup.projectRows(spreadsheet, status, BT.Config.historySheet, 7, BT.Reporting.tableColumns.history, BT.Tables.historyHeaders);
    var review = BT.Setup.migrateReviewRows(BT.Setup.projectRows(spreadsheet, status, BT.Config.reviewSheet, 14, BT.Reporting.tableColumns.review, BT.Tables.reviewHeaders));
    var log = BT.Setup.projectRows(spreadsheet, status, BT.Config.logSheet, 28, BT.Reporting.tableColumns.log, BT.Setup.logHeaders);
    BT.Setup.ensureReportColumns(status);
    var rowsToClear = Math.max(3, status.getLastRow(), history.length + 2, review.length + 2, log.length + 2);
    status.getRange(1, BT.Reporting.tableColumns.history, rowsToClear, BT.Tables.historyHeaders.length).clearContent();
    status.getRange(1, BT.Reporting.tableColumns.review, rowsToClear, BT.Reporting.tableColumns.log + BT.Setup.logHeaders.length - BT.Reporting.tableColumns.review).clearContent();
    [
      { key: "history", rows: history }, { key: "review", rows: review }, { key: "log", rows: log }
    ].forEach(function (entry) {
      var definition = BT.Tables.definition(entry.key);
      status.getRange(1, definition.startColumn, 1, definition.headers.length).setValues([[definition.title].concat(Array(definition.headers.length - 1).fill(""))]);
      status.getRange(2, definition.startColumn, 1, definition.headers.length).setValues([Array(definition.headers.length).fill("")]);
      status.getRange(3, definition.startColumn, entry.rows.length, definition.headers.length).setValues(entry.rows);
    });
    var metadata = BT.Tables.metadata(spreadsheet);
    if (metadata) {
      var statusMetadata = (metadata.sheets || []).find(function (entry) { return entry.properties && entry.properties.title === BT.Config.statusSheet; });
      var requests = [];
      [
        { key: "log", oldNames: ["Audit log"] },
        { key: "review", oldNames: ["Important review cases", "Import review cases"] },
        { key: "history", oldNames: ["Action history"] }
      ].forEach(function (entry) {
        var definition = BT.Tables.definition(entry.key);
        var table = (statusMetadata && statusMetadata.tables || []).find(function (candidate) {
          return entry.oldNames.indexOf(candidate.name) !== -1 || (candidate.range && candidate.range.startColumnIndex === (entry.key === "log" ? 27 : definition.startColumn - 1));
        });
        if (!table) return;
        requests.push({ updateTable: { table: {
          tableId: table.tableId, name: definition.name,
          range: { sheetId: status.getSheetId(), startRowIndex: 2, endRowIndex: 2 + (entry.key === "log" ? log.length : entry.key === "review" ? review.length : history.length), startColumnIndex: definition.startColumn - 1, endColumnIndex: definition.startColumn - 1 + definition.headers.length },
          columnProperties: definition.headers.map(function (header, index) { return { columnIndex: index, columnName: header, columnType: "TEXT" }; })
        }, fields: "name,range,columnProperties" } });
      });
      if (requests.length) Sheets.Spreadsheets.batchUpdate({ requests: requests }, spreadsheet.getId());
    }
    ["history", "review", "log"].forEach(function (key) { BT.Tables.ensure(spreadsheet, key); });
    [BT.Config.historySheet, BT.Config.reviewSheet, BT.Config.logSheet].forEach(function (name) {
      var source = spreadsheet.getSheetByName(name);
      if (source) spreadsheet.deleteSheet(source);
    });
    return { history: history.length - 1, review: review.length - 1, log: log.length - 1 };
  },

  tableTitle: function (sourceName) {
    if (sourceName === BT.Config.historySheet) return "Action history";
    if (sourceName === BT.Config.reviewSheet) return "Import review cases";
    return "Audit log";
  },

  ensureReportColumns: function (status) {
    var required = BT.Reporting.tableColumns.log + BT.Setup.logHeaders.length - 1;
    var current = status.getMaxColumns();
    if (current < required) status.insertColumnsAfter(current, required - current);
    return required;
  },

  runDev: function () {
    return BT.Util.withDocumentLock(function () {
      var spreadsheet = BT.Util.requireDevSpreadsheet();
      BT.Setup.verifyWorkbook(spreadsheet);
      var existingConfig = spreadsheet.getSheetByName(BT.Config.configSheet);
      var existingLog = spreadsheet.getSheetByName(BT.Config.logSheet);
      var legacyConfig = existingConfig && existingConfig.getLastRow() > 0 &&
        existingConfig.getRange(1, 1, 1, 1).getValues()[0][0] === "Adapter";
      var legacyLog = BT.Setup.isLegacyLog(existingLog);
      if (existingConfig && existingConfig.getLastRow() > 0 && !legacyConfig) BT.Setup.validateConfig(existingConfig);
      if (existingLog && existingLog.getLastRow() > 0 && !legacyLog) {
        BT.Setup.ensureSheet(spreadsheet, BT.Config.logSheet, BT.Setup.logHeaders, true);
      }
      var file = DriveApp.getFileById(spreadsheet.getId());
      var parents = file.getParents();
      if (!parents.hasNext()) throw new Error("WORKBOOK_PARENT_FOLDER_REQUIRED");
      var parent = parents.next();
      var folders = {};
      folders.inbox = BT.Setup.getOrCreateFolder(parent, BT.Config.inboxFolderIdProperty, BT.Config.folderNames.inbox);
      folders.processed = BT.Setup.getOrCreateFolder(parent, BT.Config.processedFolderIdProperty, BT.Config.folderNames.processed);
      folders.rejected = BT.Setup.getOrCreateFolder(parent, BT.Config.rejectedFolderIdProperty, BT.Config.folderNames.rejected);
      folders.backups = BT.Setup.getOrCreateFolder(parent, BT.Config.backupsFolderIdProperty, BT.Config.folderNames.backups);
      var oldProjectSheets = [BT.Config.historySheet, BT.Config.reviewSheet, BT.Config.logSheet].some(function (name) { return spreadsheet.getSheetByName(name); });
      var horizontal = existingConfig && existingConfig.getRange(1, 1, 1, 1).getValues()[0][0] === BT.Setup.configSections.accounts;
      var spacingNeeded = existingConfig && !legacyConfig && !horizontal;
      var duplicateMissing = !spreadsheet.getSheetByName(BT.Config.duplicateSheet);
      var ledgerTitleNeeded = BT.SourceRegistry.ledgerSheetNames().some(function (name) {
        return BT.Schema.ledgerHeaderRow(spreadsheet.getSheetByName(name)) === 1;
      });
      var statusBefore = spreadsheet.getSheetByName(BT.Config.statusSheet);
      var reportLayoutNeeded = statusBefore && [
        { name: BT.Config.historySheet, column: BT.Reporting.tableColumns.history, headers: BT.Tables.historyHeaders },
        { name: BT.Config.reviewSheet, column: BT.Reporting.tableColumns.review, headers: BT.Tables.reviewHeaders },
        { name: BT.Config.logSheet, column: BT.Reporting.tableColumns.log, headers: BT.Setup.logHeaders }
      ].some(function (entry) {
        var column = entry.column;
        if (statusBefore.getMaxColumns() < column) return true;
        return statusBefore.getRange(1, column, 1, 1).getValues()[0][0] !== BT.Setup.tableTitle(entry.name) ||
          !BT.Setup.rowsAt(statusBefore, column, entry.headers);
      });
      var tableMetadata = BT.Tables.metadata(spreadsheet);
      var nativeTableNeeded = Boolean(tableMetadata) && ["history", "review", "accounts", "sourceFormats", "rules", "guide"].some(function (key) {
        return !BT.Tables.native(spreadsheet, key, true);
      });
      var backup = legacyConfig || legacyLog || oldProjectSheets || spacingNeeded || duplicateMissing || ledgerTitleNeeded || reportLayoutNeeded || nativeTableNeeded ? BT.Backup.create(spreadsheet, "Repair") : null;
      if (legacyConfig) BT.Setup.migrateLegacyConfig(existingConfig);
      if (existingConfig && !horizontal) BT.Setup.reformatConfig(existingConfig);
      if (legacyLog) BT.Setup.migrateLegacyLog(existingLog);
      if (!spreadsheet.getSheetByName(BT.Config.statusSheet)) {
        BT.Setup.ensureSheet(spreadsheet, BT.Config.statusSheet, ["Section", "Item", "Status", "Details", "Updated At"], false);
      }
      var status = spreadsheet.getSheetByName(BT.Config.statusSheet);
      BT.Setup.migrateProjectTables(spreadsheet, status);
      status.hideColumns(BT.Reporting.tableColumns.log, BT.Setup.logHeaders.length);
      var config = existingConfig || spreadsheet.insertSheet(BT.Config.configSheet);
      BT.DuplicateLedger.ensure(spreadsheet);
      BT.SourceRegistry.ledgerSheetNames().forEach(function (name) {
        var ledger = spreadsheet.getSheetByName(name);
        if (BT.Schema.ledgerHeaderRow(ledger) === 2) return;
        var headers = ledger.getRange(1, 1, 1, ledger.getLastColumn()).getValues()[0].map(String);
        var adapter = BT.HealthAudit.adapterForSheet(name, headers);
        if (!adapter) throw new Error("UNRECOGNIZED_LEDGER_SCHEMA");
        var date = BT.LedgerWriter.dataThrough({ sheet: ledger, headers: headers, headerRow: 1 }, adapter);
        ledger.insertRowsBefore(1, 1);
        ledger.getRange(1, 1, 1, 1).setValues([[BT.Schema.ledgerTitle(name, "", date)]]);
        ledger.setFrozenRows(2);
        if (date) BT.Util.getScriptProperties().setProperty(BT.Config.dataThroughPrefix + name, date);
      });
      var seeded = BT.Setup.seedConfig(config);
      BT.Setup.formatConfig(config);
      ["accounts", "sourceFormats", "rules", "guide", "duplicates"].forEach(function (key) { BT.Tables.ensure(spreadsheet, key); });
      BT.Reporting.show("Setup", [{ item: "DEV configuration", status: "READY", details: "Folders and project sheets are available; routing rows added=" + seeded }], {
        backup: backup, nextAction: "Analyze a sanitized DEV Inbox file before any import."
      });
      return { status: "READY", folders: Object.keys(folders), spreadsheetId: spreadsheet.getId(), seededConfigRows: seeded };
    });
  },

  run: function (confirmed) {
    var properties = BT.Util.getScriptProperties();
    var environment = properties.getProperty(BT.Config.environmentProperty);
    var buildEnvironment = typeof BT_BUILD_ENVIRONMENT === "string" ? BT_BUILD_ENVIRONMENT : null;
    if (environment === BT.Config.expectedEnvironment) {
      return BT.ProductionSetup.apply({ bindInstallation: false });
    }
    if (!environment && buildEnvironment !== BT.Config.productionEnvironment) {
      return BT.Setup.runDev();
    }
    if (!confirmed) return BT.ProductionSetup.preview();
    return BT.ProductionSetup.apply();
  }
};

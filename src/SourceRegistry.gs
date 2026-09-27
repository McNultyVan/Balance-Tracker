BT.SourceRegistry = (function () {
  // Installation data (accounts, source formats, default detection rules) comes from
  // BT_INSTALLATION_CONFIG, generated from the ignored local installation config. It is read on
  // first use, never at file load, because Apps Script does not guarantee file load order.
  function installation() {
    if (typeof BT_INSTALLATION_CONFIG === "undefined") throw new Error("INSTALLATION_CONFIG_REQUIRED");
    return BT_INSTALLATION_CONFIG;
  }

  function account(accountId, destinationTab, destinationWorkbook, stableLedgerKey, ledgerTitle) {
    var entry = { accountId: accountId, stableLedgerKey: stableLedgerKey || destinationTab, destinationWorkbook: destinationWorkbook, destinationTab: destinationTab };
    if (ledgerTitle) entry.ledgerTitle = ledgerTitle;
    return Object.freeze(entry);
  }

  function sourceFormat(accounts, sourceFormatId, accountId, description, headers, mapping, options) {
    var settings = options || {};
    var owner = accounts.find(function (entry) { return entry.accountId === accountId; });
    if (!owner) throw new Error("INVALID_SOURCE_FORMAT_ACCOUNT: " + sourceFormatId);
    var strongFields = settings.strongIdFields || [];
    var identityStrategy = strongFields.length
      ? "STRONG " + strongFields.join(" + ") + "; WEAK fallback"
      : (settings.mediumIdPattern ? "MEDIUM memo token; WEAK fallback" : "WEAK occurrence-aware");
    return Object.freeze({
      sourceFormatId: sourceFormatId,
      accountId: accountId,
      destinationWorkbook: owner.destinationWorkbook,
      destinationTab: owner.destinationTab,
      stableLedgerKey: owner.stableLedgerKey,
      formatDescription: description,
      acceptedHeaders: Object.freeze(headers.map(function (value) { return Object.freeze(value.slice()); })),
      mapping: Object.freeze(mapping),
      headerAliases: Object.freeze(settings.headerAliases || {}),
      fields: Object.freeze(Object.values(mapping).filter(function (value, index, values) { return values.indexOf(value) === index; })),
      dataThroughField: settings.dataThroughField,
      identityStrategy: identityStrategy,
      strongIdFields: Object.freeze(strongFields),
      mediumIdPattern: settings.mediumIdPattern || null,
      weakFields: Object.freeze(settings.weakFields || []),
      payloadFields: Object.freeze(settings.payloadFields || Object.values(mapping)),
      prohibitedFields: Object.freeze(settings.prohibitedFields || []),
      trailingRowPolicy: settings.trailingRowPolicy || null,
      trailingRowStartPattern: settings.trailingRowStartPattern || null,
      destinationHeaders: Object.freeze(settings.destinationHeaders || {}),
      version: settings.version || "1"
    });
  }

  function copy(value) {
    return JSON.parse(JSON.stringify(value));
  }

  function build(config) {
    var accounts = config.accounts.map(function (entry) {
      return account(entry.accountId, entry.destinationTab, config.destinationWorkbook, entry.stableLedgerKey, entry.ledgerTitle);
    });
    var sourceFormats = config.sourceFormats.map(function (entry) {
      var settings = copy(entry);
      return sourceFormat(accounts, entry.sourceFormatId, entry.accountId, entry.formatDescription, settings.acceptedHeaders, settings.mapping, settings);
    });
    // A rule marked legacyMigrationSkip is never seeded; it names legacy evidence that the legacy
    // Config migration drops instead of carrying forward.
    var rule = function (entry) {
      return Object.freeze({ sourceFormatId: entry.sourceFormatId, evidenceType: entry.evidenceType, evidenceValue: entry.evidenceValue, enabled: entry.enabled !== false });
    };
    var defaultDetectionRules = config.detectionRules.filter(function (entry) { return !entry.legacyMigrationSkip; }).map(rule);
    var legacyMigrationSkips = config.detectionRules.filter(function (entry) { return entry.legacyMigrationSkip; }).map(rule);
    return { accounts: accounts, sourceFormats: sourceFormats, defaultDetectionRules: defaultDetectionRules, legacyMigrationSkips: legacyMigrationSkips };
  }

  var built = null;
  function data() {
    if (!built) built = build(installation());
    return built;
  }

  function enabledFormats(configuration) {
    var config = configuration || {};
    return data().sourceFormats.filter(function (format) {
      var accountEnabled = !config.accounts || !config.accounts[format.accountId] || config.accounts[format.accountId].enabled !== false;
      var formatEnabled = !config.sourceFormats || !config.sourceFormats[format.sourceFormatId] || config.sourceFormats[format.sourceFormatId].enabled !== false;
      return accountEnabled && formatEnabled;
    }).map(function (format) { return resolveFormat(format, config); });
  }

  function resolveFormat(format, configuration) {
    var installed = configuration && configuration.accounts && configuration.accounts[format.accountId];
    var aliases = workbookAliases(format, configuration);
    if (!installed && !aliases) return format;
    var resolved = {};
    if (installed) {
      resolved.destinationTab = installed.destinationTab || format.destinationTab;
      resolved.stableLedgerKey = installed.stableLedgerKey || format.stableLedgerKey;
      resolved.installedSheetId = installed.installedSheetId === null || installed.installedSheetId === undefined || installed.installedSheetId === "" ? null : Number(installed.installedSheetId);
    }
    if (aliases) resolved.headerAliases = aliases;
    return Object.freeze(Object.assign({}, format, resolved));
  }

  // The format's header aliases plus its enabled Config Header Aliases rows, or null when Config adds
  // none. Only header recognition changes: mapping, identity, and destination headers never do.
  function workbookAliases(format, configuration) {
    var rows = ((configuration && configuration.headerAliases) || []).filter(function (entry) {
      return entry.enabled && entry.sourceFormatId === format.sourceFormatId;
    });
    if (!rows.length) return null;
    var merged = {};
    Object.keys(format.headerAliases).forEach(function (header) { merged[header] = format.headerAliases[header].slice(); });
    rows.forEach(function (entry) {
      var list = merged[entry.expectedHeader] || (merged[entry.expectedHeader] = []);
      var known = list.some(function (alias) { return BT.CsvParser.normalizeHeader(alias) === BT.CsvParser.normalizeHeader(entry.alternateHeader); });
      if (!known) list.push(entry.alternateHeader);
    });
    Object.keys(merged).forEach(function (header) { Object.freeze(merged[header]); });
    return Object.freeze(merged);
  }

  function enabledRules(configuration, evidenceType) {
    return ((configuration && configuration.rules) || []).filter(function (rule) { return rule.enabled && rule.evidenceType === evidenceType; });
  }

  function formatsForRules(candidates, matchingRules, fileName, accountEvidence) {
    var lowerName = String(fileName || "").toLowerCase();
    var candidateIds = candidates.map(function (format) { return format.sourceFormatId; });
    var matchedIds = matchingRules.filter(function (rule) {
      if (candidateIds.indexOf(rule.sourceFormatId) === -1) return false;
      if (rule.evidenceType === "ACCOUNT_LAST4") {
        var escaped = String(rule.evidenceValue).replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
        return (accountEvidence || []).indexOf(rule.evidenceValue) !== -1 ||
          new RegExp("(^|\\D)" + escaped + "(\\D|$)").test(fileName || "");
      }
      return lowerName.indexOf(String(rule.evidenceValue).toLowerCase()) !== -1;
    }).map(function (rule) { return rule.sourceFormatId; });
    return candidates.filter(function (format, index) {
      return matchedIds.indexOf(format.sourceFormatId) !== -1 && candidates.findIndex(function (item) { return item.sourceFormatId === format.sourceFormatId; }) === index;
    });
  }

  // sampleRows are the rows after the header; a caller holding the whole file passes it with the
  // index of the first row after the header as sampleStart instead of copying the tail.
  function detect(headers, fileName, configuration, requireHeaderMatch, sampleRows, sampleStart) {
    var eligible = enabledFormats(configuration);
    var candidates = eligible.filter(function (format) {
      return BT.CsvParser.matchesAccepted(headers, format.acceptedHeaders, format.headerAliases);
    });
    if (candidates.length === 1) return candidates[0];
    if (candidates.length > 1) {
      var accountEvidence = [];
      var rows = sampleRows || [];
      for (var index = sampleStart || 0; index < rows.length; index += 1) {
        var row = rows[index];
        headers.forEach(function (header, column) {
          var value = String(row[column] || "");
          if (/account(?: number| id)?/i.test(header) && value) accountEvidence.push(BT.Sanitizer.accountTail(value));
          if (/memo|description/i.test(header)) {
            var found = value.match(/\bZ\d{2}-\d{6,8}(?:-\d{1,2})?\b/gi) || [];
            found.forEach(function (match) { accountEvidence.push(BT.Sanitizer.accountTail(match)); });
            var labelled = value.match(/\b(?:account|acct)\s*(?:number|ending\s+in|ends?\s+in|#|:)?\s*[:#-]?\s*(\d{4}|\d{1,2}-\d{1,2})\b/i);
            if (labelled) accountEvidence.push(labelled[1]);
          }
        });
      }
      var byLast4 = formatsForRules(candidates, enabledRules(configuration, "ACCOUNT_LAST4"), fileName, accountEvidence);
      if (byLast4.length === 1) return byLast4[0];
      if (byLast4.length > 1) throw new Error("AMBIGUOUS_SOURCE");
      var byFilename = formatsForRules(candidates, enabledRules(configuration, "FILENAME_CONTAINS"), fileName);
      if (byFilename.length === 1) return byFilename[0];
      throw new Error("AMBIGUOUS_SOURCE");
    }
    if (requireHeaderMatch) throw new Error("UNKNOWN_SOURCE");
    var byFilenameOnly = formatsForRules(eligible, enabledRules(configuration, "FILENAME_CONTAINS"), fileName);
    if (byFilenameOnly.length === 1) return byFilenameOnly[0];
    if (byFilenameOnly.length > 1) throw new Error("AMBIGUOUS_SOURCE");
    throw new Error("UNKNOWN_SOURCE");
  }

  return {
    allAccounts: function () { return data().accounts.slice(); },
    all: function () { return data().sourceFormats.slice(); },
    defaultDetectionRules: function () { return data().defaultDetectionRules.slice(); },
    ledgerSheetNames: function () { return data().accounts.map(function (entry) { return entry.destinationTab; }); },
    legacyMigrationSkipped: function (sourceFormatId, evidenceType, evidenceValue) {
      return data().legacyMigrationSkips.some(function (entry) {
        return entry.sourceFormatId === sourceFormatId && entry.evidenceType === evidenceType &&
          String(entry.evidenceValue).toLowerCase() === String(evidenceValue).toLowerCase();
      });
    },
    accountById: function (accountId) { return data().accounts.find(function (entry) { return entry.accountId === accountId; }) || null; },
    bySourceFormatId: function (sourceFormatId) { return data().sourceFormats.find(function (entry) { return entry.sourceFormatId === sourceFormatId; }) || null; },
    resolveFormat: function (sourceFormatId, configuration) {
      var format = data().sourceFormats.find(function (entry) { return entry.sourceFormatId === sourceFormatId; });
      return format ? resolveFormat(format, configuration || {}) : null;
    },
    resolved: function (configuration) { return data().sourceFormats.map(function (format) { return resolveFormat(format, configuration || {}); }); },
    detect: detect
  };
}());

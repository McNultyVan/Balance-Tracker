BT.Util = {
  getScriptProperties: function () {
    return PropertiesService.getScriptProperties();
  },

  getBuildId: function () {
    return typeof BT_BUILD_ID === "string" ? BT_BUILD_ID : "UNSET";
  },

  describeEnvironment: function () {
    var properties = BT.Util.getScriptProperties();
    var environment = properties.getProperty(BT.Config.environmentProperty);
    var devSpreadsheetId = properties.getProperty(BT.Config.devSpreadsheetIdProperty);
    var installationSpreadsheetId = properties.getProperty(BT.Config.installationSpreadsheetIdProperty);
    return {
      buildId: BT.Util.getBuildId(),
      environment: environment || null,
      hasDevSpreadsheetId: Boolean(devSpreadsheetId),
      hasInstallationSpreadsheetId: Boolean(installationSpreadsheetId),
      buildEnvironment: typeof BT_BUILD_ENVIRONMENT === "string" ? BT_BUILD_ENVIRONMENT : null,
      scriptId: typeof ScriptApp === "undefined" ? null : ScriptApp.getScriptId()
    };
  },

  requireDevSpreadsheet: function () {
    var properties = BT.Util.getScriptProperties();
    var environment = properties.getProperty(BT.Config.environmentProperty);
    var spreadsheetId = properties.getProperty(BT.Config.devSpreadsheetIdProperty);

    if (environment !== BT.Config.expectedEnvironment) {
      throw new Error("DEV_ENVIRONMENT_REQUIRED");
    }
    if (!spreadsheetId) {
      throw new Error("DEV_SPREADSHEET_ID_REQUIRED");
    }

    var spreadsheet = SpreadsheetApp.openById(spreadsheetId);
    if (spreadsheet.getId() !== spreadsheetId) throw new Error("DEV_SPREADSHEET_ID_MISMATCH");
    if (SpreadsheetApp.getActiveSpreadsheet) {
      var active = SpreadsheetApp.getActiveSpreadsheet();
      if (active && active.getId && active.getId() !== spreadsheetId) throw new Error("ACTIVE_WORKBOOK_MISMATCH");
    }
    return spreadsheet;
  },

  withDocumentLock: function (callback) {
    var lock = LockService.getDocumentLock();
    if (!lock.tryLock(30000)) throw new Error("DOCUMENT_LOCK_TIMEOUT");
    try {
      return callback();
    } finally {
      lock.releaseLock();
    }
  },

  // Aggregate phase durations for one operation, emitted once as a BT_PERF line. Only phase names,
  // milliseconds, and counts are recorded: never file names, identifiers, hashes, or values.
  perfTimer: function (operation) {
    var started = Date.now();
    var phases = {};
    var counts = {};
    return {
      time: function (phase, callback) {
        var start = Date.now();
        try {
          return callback();
        } finally {
          phases[phase] = (phases[phase] || 0) + Date.now() - start;
        }
      },
      count: function (name, value) { counts[name] = (counts[name] || 0) + value; },
      finish: function () {
        var summary = { operation: operation, totalMs: Date.now() - started, phasesMs: phases, counts: counts };
        if (typeof console !== "undefined" && console.log) console.log("BT_PERF " + JSON.stringify(summary));
        return summary;
      }
    };
  },

  hashBytes: function (bytes) {
    var digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, bytes);
    return digest.map(function (byte) { return (byte < 0 ? byte + 256 : byte).toString(16).padStart(2, "0"); }).join("");
  },

  sanitizeFileName: function (name) {
    return BT.Sanitizer.redact(String(name || "source.csv"));
  },

  utcTimestamp: function () {
    return Utilities.formatDate(new Date(), "Etc/UTC", "yyyy-MM-dd'T'HH:mm:ss'Z'");
  },

  safeError: function (error) {
    var message = error && error.message ? error.message : "UNKNOWN_ERROR";
    var code = message.split(":")[0];
    return /^[A-Z][A-Z0-9_ -]*$/.test(code) ? code : "UNEXPECTED_ERROR";
  },

  activeSpreadsheet: function () {
    var spreadsheet = SpreadsheetApp.getActiveSpreadsheet && SpreadsheetApp.getActiveSpreadsheet();
    if (!spreadsheet || !spreadsheet.getId) throw new Error("ACTIVE_WORKBOOK_REQUIRED");
    return spreadsheet;
  },

  requireInstallationSpreadsheet: function (options) {
    var settings = options || {};
    var properties = BT.Util.getScriptProperties();
    var environment = properties.getProperty(BT.Config.environmentProperty);
    if (environment === BT.Config.expectedEnvironment) return BT.Util.requireDevSpreadsheet();
    if (!environment && (typeof BT_BUILD_ENVIRONMENT === "undefined" || BT_BUILD_ENVIRONMENT !== BT.Config.productionEnvironment)) {
      return BT.Util.requireDevSpreadsheet();
    }
    if (!environment && typeof BT_BUILD_ENVIRONMENT === "string" && BT_BUILD_ENVIRONMENT === BT.Config.productionEnvironment) {
      if (settings.allowUninitialized === true) return BT.Util.activeSpreadsheet();
      throw new Error("INSTALLATION_SETUP_REQUIRED");
    }
    if (environment !== BT.Config.productionEnvironment) throw new Error("INSTALLATION_ENVIRONMENT_REQUIRED");
    if (typeof BT_BUILD_ENVIRONMENT === "string" && BT_BUILD_ENVIRONMENT !== BT.Config.productionEnvironment) {
      throw new Error("BUILD_ENVIRONMENT_MISMATCH");
    }
    var active = BT.Util.activeSpreadsheet();
    var installedId = properties.getProperty(BT.Config.installationSpreadsheetIdProperty);
    if (!installedId) {
      if (settings.allowUninitialized === true) return active;
      throw new Error("INSTALLATION_SETUP_REQUIRED");
    }
    if (active.getId() !== installedId) throw new Error("ACTIVE_WORKBOOK_MISMATCH");
    return active;
  },

  bindInstallationSpreadsheet: function (spreadsheet) {
    var properties = BT.Util.getScriptProperties();
    var environment = properties.getProperty(BT.Config.environmentProperty);
    if (environment && environment !== BT.Config.productionEnvironment) {
      throw new Error("PRODUCTION_ENVIRONMENT_REQUIRED");
    }
    if (typeof BT_BUILD_ENVIRONMENT === "string" && BT_BUILD_ENVIRONMENT !== BT.Config.productionEnvironment) throw new Error("BUILD_ENVIRONMENT_MISMATCH");
    var active = BT.Util.activeSpreadsheet();
    if (active.getId() !== spreadsheet.getId()) throw new Error("ACTIVE_WORKBOOK_MISMATCH");
    var installedId = properties.getProperty(BT.Config.installationSpreadsheetIdProperty);
    if (installedId && installedId !== spreadsheet.getId()) throw new Error("INSTALLATION_ALREADY_BOUND");
    properties.setProperty(BT.Config.environmentProperty, BT.Config.productionEnvironment);
    properties.setProperty(BT.Config.installationSpreadsheetIdProperty, spreadsheet.getId());
    return spreadsheet;
  },

  errorLocation: function (error, label) {
    var message = error && error.message ? error.message : "";
    var match = message.match(/source row\s+(\d+)/i);
    if (match) return BT.Reporting.formatRows(label || "Source", [Number(match[1])]);
    return (label || "File") + "-level";
  }
};

BT.ImportController = {
  // Stands in for a BT_PERF timer when a caller does not measure.
  untimed: { time: function (_phase, callback) { return callback(); }, count: function () {} },

  planFile: function (spreadsheet, source, successfulHashes, routingConfiguration, ledgerStates, sameInboxDuplicate, timer, context) {
    var perf = timer || BT.ImportController.untimed;
    var analysis = null;
    try {
      analysis = perf.time("csvAnalysis", function () { return BT.Adapters.analyze(source.text, source.name, routingConfiguration); });
      // Formats sharing a ledger may need different business columns, so each destination and
      // source-format pair is inspected (and schema-checked) once per pass.
      var inspectionKey = analysis.adapter.destinationTab + "\u001f" + analysis.adapter.sourceFormatId;
      var inspections = context && context.inspections;
      var inspection = inspections && inspections[inspectionKey] || perf.time("ledgerInspection", function () {
        return BT.LedgerWriter.inspect(spreadsheet, analysis.adapter, context && Object.hasOwn(context, "metadata") ? { metadata: context.metadata } : undefined);
      });
      if (inspections) inspections[inspectionKey] = inspection;
      var stateKey = analysis.adapter.destinationTab;
      // Historical identity is reconstructed and indexed once per ledger; plan() keeps it as that
      // ledger's reconciliation state, which each later file's accepted rows extend.
      var identityDiagnostics = [];
      var historical = ledgerStates && ledgerStates[stateKey] ? null :
        perf.time("historicalIdentity", function () { return BT.Identity.state(BT.LedgerWriter.existingIdentity(inspection, identityDiagnostics)); });
      var state = historical || ledgerStates[stateKey];
      if (successfulHashes[source.hash] || sameInboxDuplicate) {
        return { source: source, adapter: analysis.adapter, inspection: inspection, dataThrough: analysis.dataThrough, classified: [], newRecords: [], duplicateCount: analysis.records.length, conflictCount: 0, status: "READY", reason: sameInboxDuplicate ? "SAME_INBOX_CONTENT_DUPLICATE" : "FILE_ALREADY_PROCESSED", historicalIdentity: historical, identityDiagnostics: identityDiagnostics };
      }
      var importedAt = BT.Util.utcTimestamp();
      analysis.records.forEach(function (record) {
        record.adapter = analysis.adapter;
        record.sourceFileHash = source.hash;
        record.sourceFileName = source.safeName;
        record.importedAt = importedAt;
        // How a later kept overlap refers to this row once it is accepted.
        record.ledgerRow = "planned in " + source.safeName;
      });
      var classified = perf.time("reconciliation", function () { return BT.Identity.reconcile(analysis.records, state); });
      var conflicts = [];
      return {
        source: source,
        adapter: analysis.adapter,
        inspection: inspection,
        dataThrough: analysis.dataThrough,
        classified: classified,
        newRecords: classified.filter(function (item) { return ["NEW", "KEPT_OVERLAP"].indexOf(item.status) !== -1; }).map(function (item) { return item.row; }),
        keptOverlaps: classified.filter(function (item) { return item.status === "KEPT_OVERLAP"; }),
        duplicateCount: classified.filter(function (item) { return item.status === "DUPLICATE"; }).length,
        conflictCount: conflicts.length,
        status: conflicts.length ? "REJECTED" : "READY",
        reason: conflicts.length ? conflicts[0].status : (sameInboxDuplicate ? "SAME_INBOX_CONTENT_DUPLICATE" : ""),
        historicalIdentity: historical,
        identityDiagnostics: identityDiagnostics
      };
    } catch (error) {
      return { source: source, adapter: analysis ? analysis.adapter : null, status: "REJECTED", reason: BT.Util.safeError(error),
        affectedRows: BT.Util.errorLocation(error, "Source"), newRecords: [], duplicateCount: 0, conflictCount: 0 };
    }
  },

  plan: function (timer) {
    var perf = timer || BT.ImportController.untimed;
    // Preflight is target-local: routing configuration and each targeted ledger are validated here,
    // while whole-workbook validation belongs to Setup and Workbook Health.
    var spreadsheet = perf.time("configuration", function () { return BT.Util.requireInstallationSpreadsheet(); });
    var files = perf.time("inbox", function () { return BT.DriveInbox.list(); });
    perf.count("files", files.length);
    var successfulHashes = perf.time("configuration", function () { return BT.Reporting.successfulFileHashes(spreadsheet); });
    var routingConfiguration = perf.time("configuration", function () { return BT.Setup.routingConfiguration(spreadsheet); });
    // One Sheets metadata snapshot and one inspection per ledger and format serve this read-only pass.
    var context = { metadata: perf.time("sheetsMetadata", function () { return BT.Tables.metadata(spreadsheet); }), inspections: {} };
    var ledgerStates = {};
    var seenInboxHashes = {};
    // Historical rows each targeted ledger could not score for identity, by destination tab.
    var unscored = {};
    var plans = files.map(function (source) {
      var plan = BT.ImportController.planFile(spreadsheet, source, successfulHashes, routingConfiguration, ledgerStates, Boolean(seenInboxHashes[source.hash]), perf, context);
      seenInboxHashes[source.hash] = true;
      // A READY file's accepted rows are already in its ledger's state: reconciliation adds them.
      if (plan.status === "READY" && plan.adapter) {
        var target = plan.adapter.destinationTab;
        if (!ledgerStates[target]) {
          ledgerStates[target] = plan.historicalIdentity;
          if (plan.identityDiagnostics.length) unscored[target] = plan.identityDiagnostics;
        }
      }
      delete plan.historicalIdentity;
      delete plan.identityDiagnostics;
      return plan;
    });
    return { spreadsheet: spreadsheet, routingConfiguration: routingConfiguration, files: plans, unscoredHistoricalRows: unscored };
  },

  // What Import needs to carry out this analysis without planning again. Per ledger: the structure
  // and data edge it was analyzed against. Per file: its content hash, route, outcome, and the source
  // rows approved for writing, with a digest of their final Record IDs and the source rows whose ID
  // was adjusted for a collision. Kept-overlap differences are stored sanitized, as the duplicate
  // table records them. No CSV content, normalized rows, or ledger rows are stored.
  recordIdsDigest: function (records) {
    return BT.Identity.hash(records.map(function (record) { return record.recordId; }).join(","));
  },

  manifest: function (plan) {
    var targets = {};
    var files = plan.files.map(function (filePlan) {
      var entry = { fileId: filePlan.source.id, hash: filePlan.source.hash, safeName: filePlan.source.safeName,
        status: filePlan.status, reason: filePlan.reason || "", affectedRows: filePlan.affectedRows || "" };
      if (filePlan.adapter) {
        entry.accountId = filePlan.adapter.accountId;
        entry.sourceFormatId = filePlan.adapter.sourceFormatId;
        entry.target = filePlan.adapter.destinationTab;
      }
      if (filePlan.status !== "READY" || !filePlan.adapter || !filePlan.inspection) {
        entry.reviewCase = filePlan.reviewCase || "";
        return entry;
      }
      var inspection = filePlan.inspection;
      var region = inspection.region;
      if (!targets[entry.target]) {
        targets[entry.target] = { destinationTab: entry.target, stableLedgerKey: filePlan.adapter.stableLedgerKey || entry.target,
          accountId: filePlan.adapter.accountId, sheetId: inspection.sheet.getSheetId(), headerRow: inspection.headerRow,
          headers: Array.from(inspection.headers), tableId: region.table ? region.table.tableId : null,
          lastDataRow: region.lastDataRow, tableLastRow: region.tableLastRow,
          // The ledger's latest date as analyzed, read from the body Analyze already holds.
          dataThrough: BT.LedgerWriter.dataThrough(inspection, filePlan.adapter) };
      }
      entry.dataThrough = filePlan.dataThrough || null;
      entry.duplicateCount = filePlan.duplicateCount;
      entry.rows = filePlan.newRecords.map(function (record) { return record.sourceRow; });
      entry.adjustedRows = filePlan.newRecords.filter(function (record) { return record.recordIdAdjusted; }).map(function (record) { return record.sourceRow; });
      entry.recordIdsDigest = BT.ImportController.recordIdsDigest(filePlan.newRecords);
      entry.keptOverlaps = (filePlan.keptOverlaps || []).map(function (item) {
        return { sourceRow: item.row.sourceRow, existingRow: item.existing && item.existing.ledgerRow || "planned",
          differences: BT.DuplicateLedger.safeDifferences(item.differences) };
      });
      return entry;
    });
    return { schema: BT.ImportApproval.schemaVersion, buildId: BT.Util.getBuildId(), analyzedAt: BT.Util.utcTimestamp(), targets: targets, files: files };
  },

  reportRows: function (plan) {
    if (plan.files.length === 0) return [{ item: "Inbox", status: "EMPTY", details: "No CSV files found" }];
    var rows = plan.files.map(function (filePlan) {
      var details = filePlan.reason ? BT.Reporting.explain(filePlan.reason) : ("new=" + filePlan.newRecords.length + ", exact duplicate=" + filePlan.duplicateCount + ", kept overlap=" + (filePlan.keptOverlaps || []).length + ", dataThrough=" + (filePlan.dataThrough || "n/a"));
      return { item: filePlan.source.safeName + (filePlan.adapter ? " → " + filePlan.adapter.destinationTab : ""), status: filePlan.status,
        details: details, affectedRows: filePlan.affectedRows || "", reviewCase: filePlan.reviewCase || "" };
    });
    var unscored = plan.unscoredHistoricalRows || {};
    Object.keys(unscored).forEach(function (target) {
      var diagnostics = unscored[target];
      rows.push({ item: target, status: "WARNING",
        details: diagnostics.length + " existing row" + (diagnostics.length === 1 ? "" : "s") + ": " + BT.Reporting.explain("HISTORICAL_IDENTITY_UNSCORED") + " Codes: " +
          Array.from(new Set(diagnostics.map(function (entry) { return entry.code; }))).join(", "),
        affectedRows: BT.Reporting.formatRows(target, diagnostics.map(function (entry) { return entry.ledgerRow; })) });
    });
    return rows;
  },

  analyze: function () {
    var perf = BT.Util.perfTimer("Analyze");
    try {
      return BT.Util.withDocumentLock(function () {
        return BT.ImportController.analyzeLocked(perf);
      });
    } finally {
      perf.finish();
    }
  },

  // Clears any earlier approval first and stores the new approved plan only after the report is
  // written, so a failed analysis leaves no approval.
  analyzeLocked: function (perf) {
    BT.ImportApproval.clear();
    var plan = BT.ImportController.plan(perf);
    perf.time("reviewReport", function () {
      var activeCases = [];
      var keysByFile = BT.Review.recordFiles(plan.files, null, plan.spreadsheet);
      plan.files.forEach(function (filePlan, index) {
        filePlan.reviewCase = keysByFile[index][0] || "";
        activeCases = activeCases.concat(keysByFile[index]);
      });
      BT.Review.resolveMissing("Import Analysis", plan.files.map(function (filePlan) { return filePlan.source.hash; }), activeCases);
      BT.Reporting.show("Import Analysis", BT.ImportController.reportRows(plan), { spreadsheet: plan.spreadsheet, routingConfiguration: plan.routingConfiguration });
    });
    var approval = perf.time("approvalSave", function () { return BT.ImportApproval.save(BT.ImportController.manifest(plan)); });
    return {
      approval: approval.hash,
      files: plan.files.length,
      ready: plan.files.filter(function (item) { return item.status === "READY"; }).length,
      rejected: plan.files.filter(function (item) { return item.status === "REJECTED"; }).length,
      newRows: plan.files.reduce(function (sum, item) { return sum + item.newRecords.length; }, 0),
      duplicateRows: plan.files.reduce(function (sum, item) { return sum + item.duplicateCount; }, 0),
      keptOverlapRows: plan.files.reduce(function (sum, item) { return sum + (item.keptOverlaps || []).length; }, 0),
      conflictRows: plan.files.reduce(function (sum, item) { return sum + item.conflictCount; }, 0),
      unscoredHistoricalRows: Object.keys(plan.unscoredHistoricalRows || {}).reduce(function (sum, target) { return sum + plan.unscoredHistoricalRows[target].length; }, 0)
    };
  },

  importApproved: function (confirmed) {
    var perf = BT.Util.perfTimer("Import");
    try {
      return BT.Util.withDocumentLock(function () {
        return BT.ImportController.importLocked(confirmed, perf);
      });
    } finally {
      perf.finish();
    }
  },

  // The approved rows of one verified file, rebuilt from its bytes with its approved source format
  // (no routing search) and given the final Record IDs Analyze approved. The format must still route
  // to the analyzed ledger under the current Config, and the rebuilt IDs must match the approved
  // digest; otherwise the file is stale.
  approvedRecords: function (entry, source, routingConfiguration) {
    var accounts = routingConfiguration.accounts || {};
    var formats = routingConfiguration.sourceFormats || {};
    var adapter = BT.SourceRegistry.resolveFormat(entry.sourceFormatId, routingConfiguration);
    if (!adapter || adapter.accountId !== entry.accountId || adapter.destinationTab !== entry.target ||
      (accounts[adapter.accountId] && accounts[adapter.accountId].enabled === false) ||
      (formats[adapter.sourceFormatId] && formats[adapter.sourceFormatId].enabled === false)) {
      throw new Error("IMPORT_APPROVAL_STALE_FILE");
    }
    if (!entry.rows.length) return { adapter: adapter, records: [], keptOverlaps: [] };
    var bySourceRow = {};
    BT.Adapters.parseWithAdapter(source.text, adapter).records.forEach(function (record) { bySourceRow[record.sourceRow] = record; });
    var adjusted = {};
    entry.adjustedRows.forEach(function (sourceRow) { adjusted[sourceRow] = true; });
    var importedAt = BT.Util.utcTimestamp();
    var records = entry.rows.map(function (sourceRow) {
      var record = bySourceRow[sourceRow];
      if (!record) throw new Error("IMPORT_APPROVAL_STALE_FILE");
      if (adjusted[sourceRow]) record.recordId = BT.Identity.hash(record.recordId + ":" + record.payloadHash);
      return Object.assign(record, { adapter: adapter, sourceFileHash: source.hash, sourceFileName: source.safeName, importedAt: importedAt });
    });
    if (BT.ImportController.recordIdsDigest(records) !== entry.recordIdsDigest) throw new Error("IMPORT_APPROVAL_STALE_FILE");
    var keptOverlaps = entry.keptOverlaps.map(function (overlap) {
      return { row: bySourceRow[overlap.sourceRow], existing: { ledgerRow: overlap.existingRow }, differences: overlap.differences };
    });
    return { adapter: adapter, records: records, keptOverlaps: keptOverlaps };
  },

  // One planned file, checked before any backup: a READY file whose ledger is stale is blocked; any
  // file whose bytes changed or can no longer be read is blocked; a READY file's approved rows are
  // rebuilt. A blocked file is left in the Inbox.
  prepareFile: function (entry, targets, routingConfiguration, perf) {
    var item = { entry: entry, blocked: null, source: null, adapter: null, records: [], keptOverlaps: [] };
    if (entry.status === "READY" && (!targets[entry.target] || targets[entry.target].stale)) {
      item.blocked = "IMPORT_APPROVAL_STALE_TARGET";
      return item;
    }
    item.source = perf.time("sourceVerification", function () { return BT.ImportApproval.verifySource(entry); });
    if (!item.source) {
      item.blocked = "IMPORT_APPROVAL_STALE_FILE";
      return item;
    }
    if (entry.status !== "READY") return item;
    try {
      Object.assign(item, perf.time("sourceReconstruction", function () { return BT.ImportController.approvedRecords(entry, item.source, routingConfiguration); }));
    } catch (error) {
      item.blocked = BT.Util.safeError(error);
    }
    return item;
  },

  // An inspection of an analyzed ledger built from its approved snapshot and the verified current
  // table, so Import appends without rereading the ledger body.
  targetInspection: function (spreadsheet, snapshot, verified, adapter) {
    var table = verified.table || null;
    return { spreadsheet: spreadsheet, sheet: verified.sheet, adapter: adapter, headerRow: snapshot.headerRow, headers: snapshot.headers,
      region: { table: table, headerRow: snapshot.headerRow, headers: snapshot.headers, lastDataRow: snapshot.lastDataRow,
        tableLastRow: table ? table.range.endRowIndex : snapshot.tableLastRow, populated: snapshot.lastDataRow > snapshot.headerRow } };
  },

  // Executes the stored analysis; nothing is planned or reconciled again. The approved plan must be
  // present, intact, and from this build. Each analyzed ledger is checked once and each approved
  // file re-read and hashed; everything stale is classified before the single pre-write backup. A
  // stale file stays in the Inbox, a stale ledger blocks only its own files, and files added to the
  // Inbox after Analyze are not part of the plan and are left for the next analysis.
  importLocked: function (confirmed, perf) {
    var manifest = perf.time("approvalLoad", function () { return BT.ImportApproval.load(); });
    if (!confirmed) throw new Error("IMPORT_CONFIRMATION_REQUIRED");
    var spreadsheet = perf.time("configuration", function () { return BT.Util.requireInstallationSpreadsheet(); });
    var routingConfiguration = perf.time("configuration", function () { return BT.Setup.routingConfiguration(spreadsheet); });
    perf.count("files", manifest.files.length);
    var targets = perf.time("targetVerification", function () {
      var metadata = BT.Tables.metadata(spreadsheet);
      var verified = {};
      Object.keys(manifest.targets).forEach(function (key) { verified[key] = BT.ImportApproval.verifyTarget(spreadsheet, metadata, manifest.targets[key]); });
      return verified;
    });
    // Analyze planned each ledger's files in order against the rows planned before them, so once a
    // READY file with planned rows is blocked, later READY files for that ledger are blocked too.
    var blockedTargets = {};
    var items = manifest.files.map(function (entry) {
      if (entry.status === "READY" && blockedTargets[entry.target]) {
        return { entry: entry, blocked: null, dependent: true, source: null, adapter: null, records: [], keptOverlaps: [] };
      }
      var item = BT.ImportController.prepareFile(entry, targets, routingConfiguration, perf);
      if (item.blocked && entry.status === "READY" && entry.rows.length) blockedTargets[entry.target] = true;
      return item;
    });
    var writing = items.filter(function (item) { return !item.blocked && !item.dependent && item.entry.status === "READY"; });
    var mutationCount = writing.reduce(function (sum, item) { return sum + item.records.length; }, 0);
    var backup = mutationCount ? perf.time("backup", function () { return BT.Backup.create(spreadsheet, "Import"); }) : null;
    if (writing.some(function (item) { return item.keptOverlaps.length; })) BT.DuplicateLedger.ensure(spreadsheet);
    var results = [];
    var failedTargets = {};
    // Per destination: the ledger inspection advanced past this run's successful writes, and its Data
    // Through (the analyzed latest date, raised by each successful write's rows, never lowered).
    var inspections = {};
    var dataThroughs = {};
    items.forEach(function (item) {
      var entry = item.entry;
      var log = function (fields) {
        perf.time("logging", function () {
          BT.Reporting.appendLog(Object.assign({ operation: "IMPORT", fileId: entry.fileId, fileHash: entry.hash, accountId: entry.accountId,
            sourceFormatId: entry.sourceFormatId, destinationTab: entry.target }, fields), backup, spreadsheet);
        });
      };
      if (item.blocked) {
        log({ status: "BLOCKED", reason: item.blocked });
        results.push({ status: "BLOCKED", reason: item.blocked, fileName: entry.safeName, destinationTab: entry.target,
          affectedRows: item.blocked === "IMPORT_APPROVAL_STALE_TARGET" ? entry.target + "-level" : "Source file-level" });
        return;
      }
      if (entry.status !== "READY") {
        // Analyze already recorded this file's review case.
        var rejectedStatus = "REJECTED";
        perf.time("moves", function () {
          try {
            BT.DriveInbox.moveRejected(item.source.file);
          } catch {
            rejectedStatus = "REJECTED_MOVE_PENDING";
          }
        });
        log({ status: rejectedStatus, reason: entry.reason });
        results.push({ status: rejectedStatus, reason: entry.reason, fileName: entry.safeName,
          affectedRows: entry.affectedRows || "Source file-level", reviewCase: entry.reviewCase || "" });
        return;
      }
      var target = entry.target;
      if (item.dependent || failedTargets[target]) {
        var dependentReason = item.dependent ? "EARLIER_LEDGER_FILE_BLOCKED" : "EARLIER_LEDGER_WRITE_FAILED";
        log({ status: "DEPENDENT_FILE_BLOCKED", reason: dependentReason });
        results.push({ status: "DEPENDENT_FILE_BLOCKED", destinationTab: target, reason: dependentReason, fileName: entry.safeName,
          affectedRows: target + "-level" });
        return;
      }
      try {
        var inspection = inspections[target] || BT.ImportController.targetInspection(spreadsheet, manifest.targets[target], targets[target], item.adapter);
        var write = perf.time("ledgerWrites", function () { return BT.LedgerWriter.append(inspection, item.records); });
        perf.count("rowsWritten", write.count);
        inspections[target] = perf.time("postWriteVerification", function () { return BT.LedgerWriter.verify(inspection, write, item.records); });
        var dataThrough = BT.Adapters.latestDate([Object.hasOwn(dataThroughs, target) ? dataThroughs[target] : manifest.targets[target].dataThrough]
          .concat(item.records.map(function (record) { return record.fields[item.adapter.dataThroughField]; })));
        dataThroughs[target] = dataThrough;
        perf.time("duplicates", function () {
          BT.DuplicateLedger.append({ keptOverlaps: item.keptOverlaps, inspection: inspections[target], source: { safeName: item.source.safeName },
            adapter: item.adapter }, backup, spreadsheet);
        });
        if (dataThrough) BT.Util.getScriptProperties().setProperty(BT.Config.dataThroughPrefix + manifest.targets[target].stableLedgerKey, dataThrough);
        var successStatus = "SUCCESS";
        perf.time("moves", function () {
          try {
            BT.DriveInbox.moveProcessed(item.source.file);
          } catch {
            successStatus = "SUCCESS_MOVE_PENDING";
          }
        });
        log({ newCount: write.count, duplicateCount: entry.duplicateCount, status: successStatus });
        results.push({ status: successStatus, destinationTab: target, newCount: write.count,
          duplicateCount: entry.duplicateCount, keptOverlapCount: item.keptOverlaps.length,
          dataThrough: dataThrough, fileName: entry.safeName,
          affectedRows: write.count ? BT.Reporting.formatRows(target, Array.from({ length: write.count }, function (_, offset) { return write.startRow + offset; })) : "No rows written" });
      } catch (error) {
        var reason = BT.Util.safeError(error);
        failedTargets[target] = true;
        log({ status: "FAILED", reason: reason });
        results.push({ status: "FAILED", reason: reason, fileName: entry.safeName,
          affectedRows: BT.Util.errorLocation(error, target) });
      }
    });
    BT.ImportApproval.clear();
    var reportRows = results.map(function (result, index) {
      return { item: (result.fileName || ("File " + (index + 1))) + (result.destinationTab ? " → " + result.destinationTab : ""), status: result.status,
        details: result.reason ? BT.Reporting.explain(result.reason) : ("new=" + result.newCount + ", exact duplicate=" + result.duplicateCount +
          ", kept overlap=" + (result.keptOverlapCount || 0) + ", dataThrough=" + (result.dataThrough || "n/a")),
        affectedRows: result.affectedRows || "", reviewCase: result.reviewCase || "" };
    });
    perf.time("reporting", function () {
      BT.Reporting.show("Import Results", reportRows, { backup: backup, spreadsheet: spreadsheet, routingConfiguration: routingConfiguration,
        nextAction: "Compare written counts with the analysis, then inspect Processed, Rejected, and review cases." });
    });
    return { backupId: backup ? backup.id : null, results: results };
  }
};

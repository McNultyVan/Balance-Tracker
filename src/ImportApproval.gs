// The approved analysis: a compact manifest of what Analyze decided, kept in Script Properties as
// numbered chunks. A marker holding the schema, build, chunk count, and content hash is written
// last, so a partial or failed save never leaves an approval behind, and a missing or damaged chunk
// is detected on load. The manifest is bound to the build that wrote it.
BT.ImportApproval = {
  schemaVersion: 1,
  // Script Properties values are limited to 9 KB each and 500 KB per store.
  chunkBytes: 8000,
  maxBytes: 400000,

  chunkKey: function (index) {
    return BT.Config.approvalPlanProperty + "_" + index;
  },

  // JSON with every non-ASCII character escaped, so its length is its UTF-8 byte length.
  serialize: function (manifest) {
    return JSON.stringify(manifest).replace(/[\u007f-￿]/g, function (character) {
      return "\\u" + character.charCodeAt(0).toString(16).padStart(4, "0");
    });
  },

  // Removes the approved plan, its chunks, and the approval token earlier builds stored.
  clear: function () {
    var properties = BT.Util.getScriptProperties();
    properties.deleteProperty(BT.Config.approvalProperty);
    var marker = properties.getProperty(BT.Config.approvalPlanProperty);
    properties.deleteProperty(BT.Config.approvalPlanProperty);
    var recorded = 0;
    try { recorded = Number(JSON.parse(marker).chunks) || 0; } catch { recorded = 0; }
    for (var index = 0; index < recorded || properties.getProperty(BT.ImportApproval.chunkKey(index)) !== null; index += 1) {
      properties.deleteProperty(BT.ImportApproval.chunkKey(index));
    }
  },

  save: function (manifest) {
    var properties = BT.Util.getScriptProperties();
    BT.ImportApproval.clear();
    var text = BT.ImportApproval.serialize(manifest);
    if (text.length > BT.ImportApproval.maxBytes) throw new Error("IMPORT_APPROVAL_TOO_LARGE");
    var chunks = [];
    for (var offset = 0; offset < text.length; offset += BT.ImportApproval.chunkBytes) chunks.push(text.slice(offset, offset + BT.ImportApproval.chunkBytes));
    var hash = BT.Identity.hash(text);
    var written = 0;
    try {
      chunks.forEach(function (chunk, index) {
        properties.setProperty(BT.ImportApproval.chunkKey(index), chunk);
        written = index + 1;
      });
      properties.setProperty(BT.Config.approvalPlanProperty, JSON.stringify({
        schema: BT.ImportApproval.schemaVersion, buildId: manifest.buildId, chunks: chunks.length, hash: hash
      }));
    } catch (error) {
      properties.deleteProperty(BT.Config.approvalPlanProperty);
      for (var index = 0; index < written; index += 1) properties.deleteProperty(BT.ImportApproval.chunkKey(index));
      throw error;
    }
    return { chunks: chunks.length, bytes: text.length, hash: hash };
  },

  // The approved file, re-read by Drive ID, when its bytes still hash to what Analyze approved;
  // otherwise null. Name, size, and modification time are not compared: matching bytes are the test.
  verifySource: function (entry) {
    var source;
    try {
      source = BT.DriveInbox.read(entry.fileId);
    } catch {
      return null;
    }
    return source && source.hash === entry.hash ? source : null;
  },

  // Whether an analyzed ledger is still the one Analyze planned against, checked from one metadata
  // snapshot and a few cells rather than by rereading the ledger: same sheet (name and ID), same
  // native table (or still none), identical header cells, a table that still covers the analyzed
  // data, and an unchanged data edge (the last analyzed data row still filled and the row after it
  // blank, or for an empty ledger the first body row still blank). Edits inside the historical body
  // that leave the edge and structure unchanged are deliberately not detected here.
  verifyTarget: function (spreadsheet, metadata, target) {
    var stale = function (reason) { return { stale: true, reason: reason }; };
    var sheet = spreadsheet.getSheetByName(target.destinationTab);
    if (!sheet || sheet.getSheetId() !== target.sheetId) return stale("TARGET_SHEET_CHANGED");
    var table;
    try {
      table = metadata ? BT.Tables.ledgerCandidate(metadata, sheet, target.headerRow, target.accountId) : null;
    } catch {
      return stale("TARGET_TABLE_CHANGED");
    }
    if ((table ? table.tableId : null) !== target.tableId) return stale("TARGET_TABLE_CHANGED");
    var width = target.headers.length;
    if (table && (table.range.endColumnIndex !== width || table.range.endRowIndex < target.lastDataRow)) return stale("TARGET_TABLE_CHANGED");
    var header = sheet.getRange(target.headerRow, 1, 1, width).getValues()[0].map(function (value) { return String(value).trim(); });
    if (JSON.stringify(header) !== JSON.stringify(Array.from(target.headers))) return stale("TARGET_HEADERS_CHANGED");
    var populated = target.lastDataRow > target.headerRow;
    var first = populated ? target.lastDataRow : target.headerRow + 1;
    var rows = sheet.getRange(first, 1, first + 1 <= sheet.getMaxRows() ? 2 : 1, width).getValues();
    var edge = populated ? !BT.Tables.isBlankRow(rows[0]) && (rows.length < 2 || BT.Tables.isBlankRow(rows[1])) : BT.Tables.isBlankRow(rows[0]);
    if (!edge) return stale("TARGET_DATA_CHANGED");
    return { stale: false, sheet: sheet, table: table };
  },

  // The stored manifest, or IMPORT_APPROVAL_MISSING (none), IMPORT_APPROVAL_INVALID (incomplete or
  // damaged), or IMPORT_APPROVAL_STALE (written by a different build).
  load: function () {
    var properties = BT.Util.getScriptProperties();
    var stored = properties.getProperty(BT.Config.approvalPlanProperty);
    if (!stored) throw new Error("IMPORT_APPROVAL_MISSING");
    var marker;
    try { marker = JSON.parse(stored); } catch { throw new Error("IMPORT_APPROVAL_INVALID"); }
    if (!marker || marker.schema !== BT.ImportApproval.schemaVersion || !(marker.chunks >= 1)) throw new Error("IMPORT_APPROVAL_INVALID");
    if (marker.buildId !== BT.Util.getBuildId()) throw new Error("IMPORT_APPROVAL_STALE");
    var chunks = [];
    for (var index = 0; index < marker.chunks; index += 1) {
      var chunk = properties.getProperty(BT.ImportApproval.chunkKey(index));
      if (chunk === null || chunk === undefined) throw new Error("IMPORT_APPROVAL_INVALID");
      chunks.push(chunk);
    }
    var text = chunks.join("");
    if (BT.Identity.hash(text) !== marker.hash) throw new Error("IMPORT_APPROVAL_INVALID");
    var manifest;
    try { manifest = JSON.parse(text); } catch { throw new Error("IMPORT_APPROVAL_INVALID"); }
    if (!manifest || manifest.schema !== BT.ImportApproval.schemaVersion || manifest.buildId !== marker.buildId) throw new Error("IMPORT_APPROVAL_INVALID");
    return manifest;
  }
};

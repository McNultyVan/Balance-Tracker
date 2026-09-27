BT.Adapters = {
  parseDate: function (value) {
    if (Object.prototype.toString.call(value) === "[object Date]" && !Number.isNaN(value.getTime())) {
      return Utilities.formatDate(value, "Etc/UTC", "yyyy-MM-dd");
    }
    var text = String(value || "").trim();
    var iso = text.match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if (iso) return BT.Adapters.validatedDate(Number(iso[1]), Number(iso[2]), Number(iso[3]));
    var match = text.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2}|\d{4})$/);
    if (!match) throw new Error("INVALID_DATE");
    var year = Number(match[3]);
    if (year < 100) year += 2000;
    return BT.Adapters.validatedDate(year, Number(match[1]), Number(match[2]));
  },

  validatedDate: function (year, month, day) {
    var date = new Date(Date.UTC(year, month - 1, day));
    if (date.getUTCFullYear() !== year || date.getUTCMonth() !== month - 1 || date.getUTCDate() !== day) throw new Error("INVALID_DATE");
    return String(year).padStart(4, "0") + "-" + String(month).padStart(2, "0") + "-" + String(day).padStart(2, "0");
  },

  // The latest of a list of ISO dates (blank entries ignored), or null.
  latestDate: function (dates) {
    return dates.reduce(function (latest, date) { return date && (latest === null || date > latest) ? date : latest; }, null);
  },

  parseNumber: function (value) {
    if (typeof value === "number") {
      if (!Number.isFinite(value)) throw new Error("INVALID_NUMBER");
      return value;
    }
    var text = String(value === null || value === undefined ? "" : value).trim();
    if (text === "") return null;
    var accounting = /^\(.*\)$/.test(text);
    if (accounting) text = text.slice(1, -1).trim();
    if (/[()%eE]/.test(text)) throw new Error("INVALID_NUMBER");
    var match = text.match(/^([+-]?)([$€£¥]?)([+-]?)((?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d+)?)$/);
    if (!match || (match[1] && match[3]) || (accounting && (match[1] || match[3]))) throw new Error("INVALID_NUMBER");
    var sign = match[1] || match[3];
    var number = Number(match[4].replace(/,/g, ""));
    if (!Number.isFinite(number)) throw new Error("INVALID_NUMBER");
    if (accounting || sign === "-") return -number;
    return number;
  },

  // A ledger row keyed by the adapter's source headers, read from whichever source, destination, or
  // whitespace-equivalent header the ledger carries, so it can be mapped like a CSV row.
  sourceObject: function (adapter, headers, row) {
    var source = {};
    Object.keys(adapter.mapping).forEach(function (sourceHeader) {
      var field = adapter.mapping[sourceHeader];
      var destination = BT.Schema.destinationHeader(adapter, field);
      var column = headers.indexOf(sourceHeader);
      if (column === -1) column = headers.indexOf(destination);
      if (column === -1) column = headers.findIndex(function (header) { return BT.CsvParser.normalizeHeader(header) === BT.CsvParser.normalizeHeader(sourceHeader); });
      source[sourceHeader] = column === -1 ? "" : row[column];
    });
    return source;
  },

  mapFields: function (adapter, source) {
    var fields = {};
    Object.keys(adapter.mapping).forEach(function (header) {
      var field = adapter.mapping[header];
      var value = source[header];
      if (/(_date|^date$)/.test(field) && String(value || "").trim() !== "") value = BT.Adapters.parseDate(value);
      if (["amount", "debit", "credit", "quantity", "price", "commission", "fees", "accrued_interest", "total", "exchange_rate", "balance"].indexOf(field) !== -1) {
        value = BT.Adapters.parseNumber(value);
      }
      if (field === "account_last4") {
        value = BT.Sanitizer.accountTail(value);
      }
      if (typeof value === "string" && field !== "account_last4") value = BT.Sanitizer.redact(value);
      fields[field] = value;
    });
    return fields;
  },

  normalize: function (adapter, source, sourceRow, occurrence) {
    var fields = BT.Adapters.mapFields(adapter, source);
    var identity = BT.Identity.decorate(adapter, fields, occurrence);
    return Object.assign({ accountId: adapter.accountId, sourceFormatId: adapter.sourceFormatId, destinationTab: adapter.destinationTab, sourceRow: sourceRow, fields: fields }, identity);
  },

  analyze: function (text, fileName, routingConfiguration) {
    var rawRows = BT.CsvParser.parse(text);
    if (rawRows.length === 0) throw new Error("INVALID_SCHEMA: CSV is empty");
    var adapter = null;
    for (var index = 0; index < rawRows.length; index += 1) {
      try {
        adapter = BT.SourceRegistry.detect(rawRows[index], fileName, routingConfiguration, true, rawRows, index + 1);
        break;
      } catch (error) {
        if (error.message === "AMBIGUOUS_SOURCE") throw error;
      }
    }
    if (!adapter) adapter = BT.SourceRegistry.detect(rawRows[0], fileName, routingConfiguration, false);
    if (!adapter) throw new Error("UNKNOWN_SOURCE");
    return BT.Adapters.parseRows(rawRows, adapter);
  },

  // Parses a file with an already-known adapter (an approved analysis), with no routing search.
  parseWithAdapter: function (text, adapter) {
    var rawRows = BT.CsvParser.parse(text);
    if (rawRows.length === 0) throw new Error("INVALID_SCHEMA: CSV is empty");
    return BT.Adapters.parseRows(rawRows, adapter);
  },

  // Table extraction, header alias and unknown-column validation, field mapping, identity, and Data
  // Through for parsed CSV rows under one adapter.
  parseRows: function (rawRows, adapter) {
    var table = BT.CsvParser.tableFromRows(rawRows, adapter.acceptedHeaders, adapter);
    Object.keys(adapter.headerAliases).forEach(function (canonical) {
      var accepted = [canonical].concat(adapter.headerAliases[canonical]).map(BT.CsvParser.normalizeHeader);
      if (table.headers.filter(function (header) { return accepted.indexOf(BT.CsvParser.normalizeHeader(header)) !== -1; }).length > 1) {
        throw new Error("AMBIGUOUS_SOURCE_HEADER");
      }
    });
    var expected = Object.keys(adapter.mapping).flatMap(function (header) {
      return [header].concat(adapter.headerAliases[header] || []).map(BT.CsvParser.normalizeHeader);
    });
    var extras = table.headers.filter(function (header) { return expected.indexOf(BT.CsvParser.normalizeHeader(header)) === -1; });
    var nonemptyExtras = extras.filter(function (header) {
      return table.rows.some(function (row) { return String(row.values[header] || "").trim() !== ""; });
    });
    if (nonemptyExtras.length) throw new Error("UNKNOWN_NONEMPTY_COLUMN");
    var seen = {};
    var records = table.rows.map(function (row) {
      var canonicalSource = {};
      Object.keys(adapter.mapping).forEach(function (expectedHeader) {
        var accepted = [expectedHeader].concat(adapter.headerAliases[expectedHeader] || []).map(BT.CsvParser.normalizeHeader);
        var actualHeader = table.headers.find(function (header) {
          return accepted.indexOf(BT.CsvParser.normalizeHeader(header)) !== -1;
        });
        canonicalSource[expectedHeader] = actualHeader ? row.values[actualHeader] : "";
      });
      var previewFields = BT.Adapters.mapFields(adapter, canonicalSource);
      var base = BT.Identity.fingerprint(adapter, previewFields, adapter.weakFields);
      seen[base] = (seen[base] || 0) + 1;
      return BT.Adapters.normalize(adapter, canonicalSource, row.sourceRow, seen[base]);
    });
    return {
      adapter: adapter,
      records: records,
      dataThrough: BT.Adapters.latestDate(records.map(function (record) { return record.fields[adapter.dataThroughField]; })),
      diagnostics: extras.map(function () { return "EMPTY_EXTRA_COLUMN"; }).concat(table.ignoredTrailingRows ? ["IGNORED_NON_TABULAR_TRAILER"] : [])
    };
  }
};

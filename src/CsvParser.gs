BT.CsvParser = {
  parse: function (text) {
    var normalized = String(text || "").replace(/^\uFEFF/, "");
    var rows = [];
    var row = [];
    var field = "";
    var quoted = false;

    for (var index = 0; index < normalized.length; index += 1) {
      var character = normalized[index];
      if (quoted) {
        if (character === '"' && normalized[index + 1] === '"') {
          field += '"';
          index += 1;
        } else if (character === '"') {
          quoted = false;
        } else {
          field += character;
        }
      } else if (character === '"') {
        quoted = true;
      } else if (character === ",") {
        row.push(field);
        field = "";
      } else if (character === "\n") {
        row.push(field);
        rows.push(row);
        row = [];
        field = "";
      } else if (character !== "\r") {
        field += character;
      }
    }

    if (quoted) throw new Error("INVALID_CSV: unterminated quoted field");
    if (field !== "" || row.length > 0) {
      row.push(field);
      rows.push(row);
    }

    return rows.filter(function (candidate) {
      return candidate.some(function (value) { return value.trim() !== ""; });
    });
  },

  table: function (text, acceptedHeaders, options) {
    return BT.CsvParser.tableFromRows(BT.CsvParser.parse(text), acceptedHeaders, options);
  },

  // The table of already-parsed rows, so a caller that has parsed the CSV does not parse it again.
  tableFromRows: function (rows, acceptedHeaders, options) {
    if (rows.length === 0) throw new Error("INVALID_SCHEMA: CSV is empty");
    var headerIndex = -1;
    for (var index = 0; index < rows.length; index += 1) {
      if (BT.CsvParser.matchesAccepted(rows[index], acceptedHeaders, options && options.headerAliases)) {
        headerIndex = index;
        break;
      }
    }
    if (headerIndex === -1) throw new Error("INVALID_SCHEMA: supported header not found");
    var headers = rows[headerIndex].map(function (value) { return value.trim(); });
    if (new Set(headers.map(BT.CsvParser.normalizeHeader)).size !== headers.length) {
      throw new Error("INVALID_SCHEMA: duplicate header");
    }
    var ignoredTrailingRows = 0;
    var trailerStarted = false;
    var body = [];
    for (var rowIndex = headerIndex + 1; rowIndex < rows.length; rowIndex += 1) {
      var values = rows[rowIndex];
      var offset = rowIndex - headerIndex - 1;
      if (values.length !== headers.length) {
        var validTrailerStart = trailerStarted || (options && options.trailingRowStartPattern && new RegExp(options.trailingRowStartPattern).test(String(values[0] || "")));
        if (options && options.trailingRowPolicy === "IGNORE_NON_TABULAR_TRAILER" && values.length === 1 && body.length > 0 && validTrailerStart) {
          trailerStarted = true;
          ignoredTrailingRows += 1;
          continue;
        }
        throw new Error("INVALID_SCHEMA: row width at source row " + (headerIndex + offset + 2));
      }
      if (trailerStarted) throw new Error("INVALID_SCHEMA: tabular row after trailer at source row " + (headerIndex + offset + 2));
      var record = {};
      headers.forEach(function (header, column) { record[header] = values[column]; });
      body.push({ sourceRow: headerIndex + offset + 2, values: record });
    }
    return { headers: headers, rows: body, ignoredTrailingRows: ignoredTrailingRows };
  },

  // True when the row holds every header of one accepted header list, each either as written or as
  // one of its aliases (whitespace- and case-insensitive).
  matchesAccepted: function (row, acceptedHeaders, headerAliases) {
    var actual = row.map(BT.CsvParser.normalizeHeader);
    var aliases = headerAliases || {};
    return acceptedHeaders.some(function (headers) {
      return headers.every(function (header) {
        return [header].concat(aliases[header] || []).some(function (candidate) { return actual.indexOf(BT.CsvParser.normalizeHeader(candidate)) !== -1; });
      });
    });
  },

  normalizeHeader: function (value) {
    return String(value).trim().toLowerCase().replace(/\s+/g, " ");
  },

  headerKey: function (headers) {
    return headers.map(BT.CsvParser.normalizeHeader).join("\u001f");
  }
};

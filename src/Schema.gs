BT.Schema = {
  auditFields: Object.freeze([
    "Record ID", "Payload Hash", "Identity Basis", "Identity Confidence",
    "Identity Occurrence", "Source File Hash", "Source File Name", "Source Row", "Imported At"
  ]),

  displayNames: Object.freeze({
    transaction_date: "Transaction Date", posted_date: "Posted Date", settlement_date: "Settlement Date",
    time: "Time", time_zone: "TimeZone", reference_id: "Reference Number", transaction_id: "Transaction ID",
    receipt_id: "Receipt ID", payee: "Payee", counterparty: "Counterparty", description: "Description",
    security_description: "Security Description", address: "Address", category: "Category",
    transaction_type: "Transaction Type", status: "Status", memo: "Memo", account_holder: "Account Holder",
    account_name: "Account", account_last4: "Account Last 4", action: "Action", symbol: "Symbol",
    asset_type: "Asset Type", quantity: "Quantity", price: "Price", commission: "Commission",
    fees: "Fees", accrued_interest: "Accrued Interest", amount: "Amount", debit: "Debit", credit: "Credit",
    currency: "Currency", total: "Total", exchange_rate: "Exchange Rate", balance: "Balance",
    item_title: "Item Title"
  }),

  fieldOrder: Object.freeze([
    "transaction_date", "posted_date", "settlement_date", "time", "time_zone", "reference_id", "transaction_id", "receipt_id",
    "payee", "counterparty", "description", "security_description", "address", "category", "transaction_type", "status", "memo",
    "account_holder", "account_name", "account_last4", "action", "symbol", "asset_type", "quantity", "price", "commission", "fees",
    "accrued_interest", "amount", "debit", "credit", "currency", "total", "exchange_rate", "balance", "item_title"
  ]),

  headersFor: function (adapter) {
    return adapter.fields.map(function (field) { return BT.Schema.destinationHeader(adapter, field); }).concat(BT.Schema.auditFields);
  },

  // Ledger columns keep the header each source format exports (the DEV-proven layout), so an
  // existing ledger's business columns are already canonical and Setup never renames them.
  destinationHeader: function (adapter, field) {
    var override = adapter.destinationHeaders && adapter.destinationHeaders[field];
    if (override) return override;
    var source = Object.keys(adapter.mapping).find(function (header) { return adapter.mapping[header] === field; });
    var header = source || BT.Schema.displayNames[field];
    if (!header) throw new Error("UNKNOWN_CANONICAL_FIELD: " + field);
    return header;
  },

  aliasesForField: function (adapter, field) {
    var aliases = [BT.Schema.destinationHeader(adapter, field)];
    Object.keys(adapter.mapping).forEach(function (sourceHeader) {
      if (adapter.mapping[sourceHeader] !== field) return;
      if (aliases.indexOf(sourceHeader) === -1) aliases.push(sourceHeader);
      (adapter.headerAliases[sourceHeader] || []).forEach(function (alias) {
        if (aliases.indexOf(alias) === -1) aliases.push(alias);
      });
    });
    return aliases;
  },

  fieldForHeader: function (adapter, header) {
    var normalized = String(header || "").trim();
    var matches = adapter.fields.filter(function (field) { return BT.Schema.aliasesForField(adapter, field).indexOf(normalized) !== -1; });
    if (matches.length > 1) throw new Error("AMBIGUOUS_LEDGER_HEADER: " + normalized);
    return matches[0] || null;
  },

  fieldsForAccount: function (accountId) {
    var fields = [];
    BT.SourceRegistry.all().filter(function (adapter) { return adapter.accountId === accountId; }).forEach(function (adapter) {
      adapter.fields.forEach(function (field) { if (fields.indexOf(field) === -1) fields.push(field); });
    });
    return BT.Schema.fieldOrder.filter(function (field) { return fields.indexOf(field) !== -1; });
  },

  businessHeadersForAccount: function (accountId) {
    var adapters = BT.SourceRegistry.all().filter(function (entry) { return entry.accountId === accountId; });
    return BT.Schema.fieldsForAccount(accountId).map(function (field) {
      var owner = adapters.find(function (adapter) { return adapter.fields.indexOf(field) !== -1; });
      return BT.Schema.destinationHeader(owner, field);
    });
  },

  recognizedHeadersForAccount: function (accountId) {
    var headers = [];
    BT.SourceRegistry.all().filter(function (adapter) { return adapter.accountId === accountId; }).forEach(function (adapter) {
      adapter.fields.forEach(function (field) {
        BT.Schema.aliasesForField(adapter, field).forEach(function (header) { if (headers.indexOf(header) === -1) headers.push(header); });
      });
    });
    return headers.concat(BT.Schema.auditFields);
  },

  businessHeadersForTarget: function (targetSheet) {
    var account = BT.SourceRegistry.allAccounts().find(function (entry) { return entry.destinationTab === targetSheet || entry.stableLedgerKey === targetSheet; });
    return account ? BT.Schema.businessHeadersForAccount(account.accountId) : [];
  },

  allHeadersForTarget: function (targetSheet) {
    return BT.Schema.businessHeadersForTarget(targetSheet).concat(BT.Schema.auditFields);
  },

  ledgerHeaderRow: function (sheet, accountId) {
    var values = sheet.getRange(1, 1, Math.min(2, Math.max(1, sheet.getLastRow())), Math.max(1, sheet.getLastColumn())).getValues();
    var account = accountId ? BT.SourceRegistry.accountById(accountId) : BT.SourceRegistry.allAccounts().find(function (entry) {
      return entry.destinationTab === sheet.getName() || entry.stableLedgerKey === sheet.getName();
    });
    var known = account ? BT.Schema.recognizedHeadersForAccount(account.accountId) : BT.Schema.auditFields;
    var found = values.findIndex(function (row) { return row.some(function (value) { return known.indexOf(String(value).trim()) !== -1; }); });
    if (found === -1) throw new Error("UNRECOGNIZED_LEDGER_SCHEMA");
    return found + 1;
  },

  ledgerTitle: function (sheetName, current, date) {
    var base = String(current || "").replace(/\s+up to \d{8}$/i, "").trim();
    if (!base) {
      var account = BT.SourceRegistry.allAccounts().find(function (entry) { return entry.destinationTab === sheetName; });
      base = (account && account.ledgerTitle) || sheetName;
    }
    return date ? base + " up to " + date.replace(/-/g, "") : base;
  }
};

BT.Identity = {
  stableStringify: function (value) {
    if (value === null || typeof value !== "object") return JSON.stringify(value);
    if (Array.isArray(value)) return "[" + value.map(BT.Identity.stableStringify).join(",") + "]";
    return "{" + Object.keys(value).sort().map(function (key) {
      return JSON.stringify(key) + ":" + BT.Identity.stableStringify(value[key]);
    }).join(",") + "}";
  },

  hash: function (value) {
    var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, value, Utilities.Charset.UTF_8);
    return bytes.map(function (byte) { return (byte < 0 ? byte + 256 : byte).toString(16).padStart(2, "0"); }).join("");
  },

  normalizeText: function (value) {
    return String(value === null || value === undefined ? "" : value).trim().replace(/\s+/g, " ");
  },

  fingerprint: function (adapter, fields, keys) {
    var selected = {};
    keys.forEach(function (key) { selected[key] = BT.Identity.normalizeText(fields[key]); });
    return BT.Identity.hash(BT.Identity.stableStringify({ adapter: adapter.sourceFormatId, target: adapter.stableLedgerKey || adapter.destinationTab, fields: selected }));
  },

  // Identity confidence and basis without any hashing: strong ID fields when all are present, else
  // the medium token the adapter's mediumIdPattern matches in the memo, else the weak fields. The
  // token is kept so comparison reuses it rather than rediscovering it with a second pattern.
  classify: function (adapter, fields) {
    var strongValues = adapter.strongIdFields.map(function (key) { return BT.Identity.normalizeText(fields[key]); });
    var hasStrong = strongValues.length > 0 && strongValues.every(Boolean);
    var mediumMatch = null;
    if (!hasStrong && adapter.mediumIdPattern && fields.memo) {
      mediumMatch = BT.Identity.normalizeText(fields.memo).match(new RegExp(adapter.mediumIdPattern));
    }
    return {
      confidence: hasStrong ? "STRONG" : (mediumMatch ? "MEDIUM" : "WEAK"),
      basisKeys: hasStrong ? adapter.strongIdFields : (mediumMatch ? ["memo_token"] : adapter.weakFields),
      token: mediumMatch ? mediumMatch[0] : null
    };
  },

  // The occurrence-independent identity fingerprint for a classified row.
  baseFingerprint: function (adapter, fields, classification) {
    var identityFields = fields;
    if (classification.confidence === "MEDIUM") {
      identityFields = {};
      Object.keys(fields).forEach(function (key) { identityFields[key] = fields[key]; });
      identityFields.memo_token = classification.token;
    }
    return BT.Identity.fingerprint(adapter, identityFields, classification.basisKeys);
  },

  recordId: function (baseId, confidence, occurrence) {
    return BT.Identity.hash(BT.Identity.stableStringify({ base: baseId, occurrence: confidence === "WEAK" ? occurrence : 1 }));
  },

  // occurrence is the row's ordinal among its file's rows with the same weak fields; weakKeys and
  // weakOccurrence let an ambiguous strong or medium identifier fall back to weak identity.
  decorate: function (adapter, fields, occurrence) {
    var classification = BT.Identity.classify(adapter, fields);
    var baseId = BT.Identity.baseFingerprint(adapter, fields, classification);
    return {
      recordId: BT.Identity.recordId(baseId, classification.confidence, occurrence),
      payloadHash: BT.Identity.fingerprint(adapter, fields, adapter.payloadFields),
      identityBasis: classification.basisKeys.join(" + "),
      identityKeys: classification.basisKeys,
      identityConfidence: classification.confidence,
      identityOccurrence: classification.confidence === "WEAK" ? occurrence : 1,
      identityToken: classification.token,
      weakKeys: adapter.weakFields,
      weakOccurrence: occurrence,
      baseFingerprint: baseId
    };
  },

  comparisonValue: function (field, value) {
    if (value === null || value === undefined || value === "") return "";
    if (/date$/.test(field)) {
      try { return BT.Adapters.parseDate(value); } catch { return null; }
    }
    if (["amount", "debit", "credit", "quantity", "price", "commission", "fees", "accrued_interest", "total", "exchange_rate", "balance"].indexOf(field) !== -1) {
      try { return String(BT.Adapters.parseNumber(value)); } catch { return null; }
    }
    return String(value).toLowerCase().replace(/[^a-z0-9]/g, "").replace(/\d+/g, function (digits) {
      return digits.replace(/^0+(?=\d)/, "");
    });
  },

  identityValue: function (row, key) {
    if (key === "memo_token") return row.identityToken ? BT.Identity.comparisonValue(key, row.identityToken) : "";
    return BT.Identity.comparisonValue(key, row.fields && row.fields[key]);
  },

  sameIdentifier: function (incoming, existing) {
    var left = incoming.identityKeys || String(incoming.identityBasis || "").split(" + ");
    var right = existing.identityKeys || String(existing.identityBasis || "").split(" + ");
    if (left.join("\u001f") !== right.join("\u001f") || !left.length || !left[0]) return false;
    return left.some(function (key) { return BT.Identity.identityValue(incoming, key) !== ""; }) && left.every(function (key) {
      var value = BT.Identity.identityValue(incoming, key);
      return value !== null && value === BT.Identity.identityValue(existing, key);
    });
  },

  // An exact lookup key for sameIdentifier: two rows with fields share a key exactly when
  // sameIdentifier holds between them. Null when the row can match nothing (no identity keys, an
  // unusable value, or only blank values).
  identifierKey: function (row) {
    var keys = row.identityKeys || String(row.identityBasis || "").split(" + ");
    if (!keys.length || !keys[0]) return null;
    var values = keys.map(function (key) { return BT.Identity.identityValue(row, key); });
    if (values.indexOf(null) !== -1 || values.every(function (value) { return value === ""; })) return null;
    return JSON.stringify([Array.from(keys), values]);
  },

  differences: function (incoming, existing) {
    var differences = {};
    var fields = incoming.fields || {};
    var prior = existing.fields || {};
    Object.keys(fields).filter(function (key) { return Object.hasOwn(prior, key); }).forEach(function (key) {
      if (BT.Identity.comparisonValue(key, fields[key]) !== BT.Identity.comparisonValue(key, prior[key])) {
        differences[key] = { old: prior[key], incoming: fields[key] };
      }
    });
    return differences;
  },

  // An exact lookup key for a row's weak identity (its source format's weak fields), or null.
  weakKey: function (row) {
    var keys = row.weakKeys;
    if (!row.fields || !keys || !keys.length) return null;
    var values = Array.from(keys, function (key) { return BT.Identity.comparisonValue(key, row.fields[key]); });
    if (values.indexOf(null) !== -1 || values.every(function (value) { return value === ""; })) return null;
    return JSON.stringify([Array.from(keys), values]);
  },

  // The same transaction: every shared mapped field matches, or, for a row without fields, the
  // Payload Hash does.
  exact: function (row, item) {
    return item.fields && row.fields ? Object.keys(BT.Identity.differences(row, item)).length === 0 : item.payloadHash === row.payloadHash;
  },

  // A ledger's known reconciliation state: its historical rows plus every row accepted since, by
  // any file of the same Analyze pass. It is built once per ledger and extended as rows are
  // accepted, never rebuilt per file. Rows with fields are indexed by identifier key, rows without
  // fields by Record ID. Each index entry keeps its insertion order, so candidates come back in the
  // order a scan of known rows would find them. The weak-identity index is built only when an
  // ambiguous identifier first needs it.
  state: function (existing) {
    var state = { usedIds: {}, byIdentifier: new Map(), withoutFields: new Map(), byRecordId: new Map(), byWeakKey: null, fielded: [], order: 0 };
    existing.forEach(function (row) {
      if (row.recordId) state.usedIds[row.recordId] = true;
      BT.Identity.remember(state, row);
    });
    return state;
  },

  remember: function (state, item) {
    var entry = { item: item, order: state.order, lists: [] };
    state.order += 1;
    var add = function (index, key) {
      var list = index.get(key);
      if (!list) index.set(key, list = []);
      list.push(entry);
      entry.lists.push({ index: index, key: key, list: list });
    };
    add(state.byRecordId, item.recordId);
    if (!item.fields) {
      add(state.withoutFields, item.recordId);
      return entry;
    }
    state.fielded.push(entry);
    var key = BT.Identity.identifierKey(item);
    if (key !== null) {
      add(state.byIdentifier, key);
      entry.identifier = state.byIdentifier.get(key);
    }
    if (state.byWeakKey) {
      var weak = BT.Identity.weakKey(item);
      if (weak !== null) add(state.byWeakKey, weak);
    }
    return entry;
  },

  // Removes entries remember() added, newest first, so a failed file leaves the state unchanged.
  forget: function (state, entries) {
    entries.slice().reverse().forEach(function (entry) {
      entry.lists.forEach(function (added) {
        added.list.pop();
        if (!added.list.length) added.index.delete(added.key);
      });
      if (entry.identifier) delete entry.identifier.signatures;
      if (entry.item.fields) state.fielded.pop();
      delete state.usedIds[entry.item.recordId];
    });
  },

  // An identifier is ambiguous once the known state holds more than one distinct transaction under
  // it. The distinct transactions are found incrementally and cached on the index entry list; an
  // identifier held by a single row needs no comparison.
  ambiguous: function (list) {
    if (list.length < 2) return false;
    if (!list.signatures) list.signatures = { items: [], scanned: 0 };
    var signatures = list.signatures;
    for (; signatures.scanned < list.length && signatures.items.length < 2; signatures.scanned += 1) {
      var item = list[signatures.scanned].item;
      if (!signatures.items.some(function (known) { return BT.Identity.exact(item, known); })) signatures.items.push(item);
    }
    return signatures.items.length > 1;
  },

  weakIndex: function (state) {
    if (!state.byWeakKey) {
      state.byWeakKey = new Map();
      state.fielded.forEach(function (entry) {
        var key = BT.Identity.weakKey(entry.item);
        if (key === null) return;
        var list = state.byWeakKey.get(key);
        if (!list) state.byWeakKey.set(key, list = []);
        list.push(entry);
        entry.lists.push({ index: state.byWeakKey, key: key, list: list });
      });
    }
    return state.byWeakKey;
  },

  // The known row that is occurrence `occurrence` of this exact transaction among entries, or null.
  // Weak rows reconcile one-for-one: a file's second identical row is a duplicate only when the
  // known state already holds two.
  exactOccurrence: function (row, entries, occurrence) {
    var found = 0;
    for (var index = 0; index < entries.length; index += 1) {
      if (BT.Identity.exact(row, entries[index].item)) {
        found += 1;
        if (found >= occurrence) return entries[index].item;
      }
    }
    return null;
  },

  // Classifies one row against the known state without changing it.
  match: function (state, row) {
    if (!row.fields) {
      var byRecord = (state.byRecordId.get(row.recordId) || []).map(function (entry) { return entry.item; });
      var same = byRecord.find(function (item) { return BT.Identity.exact(row, item); });
      if (same) return { status: "DUPLICATE", existing: same };
      return { status: byRecord.length ? "KEPT_OVERLAP" : "NEW", existing: byRecord[0] };
    }
    var key = BT.Identity.identifierKey(row);
    var identified = key === null ? [] : state.byIdentifier.get(key) || [];
    var legacy = state.withoutFields.get(row.recordId) || [];
    var legacyExact = legacy.find(function (entry) { return BT.Identity.exact(row, entry.item); });
    if (row.identityConfidence === "WEAK") {
      var occurrence = row.identityOccurrence || 1;
      var duplicate = BT.Identity.exactOccurrence(row, identified, occurrence) || (legacyExact && legacyExact.item);
      if (duplicate) return { status: "DUPLICATE", existing: duplicate };
      // A known occurrence with the same weak identity whose other fields changed.
      var changed = identified.length >= occurrence ? identified.find(function (entry) { return !BT.Identity.exact(row, entry.item); }) : legacy[0];
      return { status: changed ? "KEPT_OVERLAP" : "NEW", existing: changed && changed.item };
    }
    var candidates = identified.concat(legacy).sort(function (left, right) { return left.order - right.order; });
    var exact = candidates.find(function (entry) { return BT.Identity.exact(row, entry.item); });
    if (exact) return { status: "DUPLICATE", existing: exact.item };
    if (BT.Identity.ambiguous(identified)) {
      // An ambiguous identifier is evidence, not identity: the row is a duplicate only if its weak
      // identity proves a corresponding occurrence already exists, and is never a kept overlap.
      var weak = BT.Identity.weakKey(row);
      var weakDuplicate = weak === null ? null : BT.Identity.exactOccurrence(row, BT.Identity.weakIndex(state).get(weak) || [], row.weakOccurrence || 1);
      return weakDuplicate ? { status: "DUPLICATE", existing: weakDuplicate } : { status: "NEW" };
    }
    return { status: candidates.length ? "KEPT_OVERLAP" : "NEW", existing: candidates.length ? candidates[0].item : undefined };
  },

  // Classifies incoming rows in order against known, a state from BT.Identity.state or an array of
  // known rows, adding each accepted row to it so later rows and files see it. If a row cannot be
  // accepted, every row this call added is removed again before the error is rethrown.
  reconcile: function (incoming, known) {
    var state = Array.isArray(known) ? BT.Identity.state(known) : known;
    var added = [];
    try {
      return incoming.map(function (row) {
        var matched = BT.Identity.match(state, row);
        if (matched.status === "DUPLICATE") return { status: "DUPLICATE", row: row, existing: matched.existing };
        var prior = matched.status === "KEPT_OVERLAP" ? matched.existing : undefined;
        if (state.usedIds[row.recordId]) {
          row.recordId = BT.Identity.hash(row.recordId + ":" + row.payloadHash);
          row.recordIdAdjusted = true;
        }
        if (state.usedIds[row.recordId]) throw new Error("DUPLICATE_RECORD_ID_COLLISION");
        state.usedIds[row.recordId] = true;
        added.push(BT.Identity.remember(state, row));
        return { status: matched.status, row: row, existing: prior,
          differences: prior ? BT.Identity.differences(row, prior) : null };
      });
    } catch (error) {
      BT.Identity.forget(state, added);
      throw error;
    }
  }
};

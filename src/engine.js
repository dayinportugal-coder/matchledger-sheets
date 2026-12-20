/**
 * MatchLedger — Core Bank & Invoice Reconciliation Engine
 * Pure JavaScript (Google Apps Script V8 & Node.js compatible, zero dependencies).
 * Vendor: Pedro Carvalho Apps | Support: dayinportugal@gmail.com
 */

var MATCHLEDGER_FREE_ROW_LIMIT = 50;

var DEFAULT_CONFIG = {
  dateWindowDays: 5,
  feeTolerancePct: 3.0,
  feeToleranceFlat: 5.0,
  minFuzzyScore: 60,
  enableSplitDetection: true,
  enableDuplicateDetection: true,
  dateFormat: "AUTO", // "AUTO" | "DMY" | "MDY"
  isPro: false,
  maxFreeRows: MATCHLEDGER_FREE_ROW_LIMIT
};

/**
 * Parse monetary amounts in European/Portuguese (1.234,56 / 1234,56 €)
 * and US/ISO (1,234.56 / $1,234.56 / (500.00)) formats.
 * Returns a finite Number rounded to 2 decimals, or null if invalid.
 */
function parseAmount(value) {
  if (value === null || value === undefined || value === "") return null;
  if (typeof value === "number") {
    return isFinite(value) ? Math.round(value * 100) / 100 : null;
  }

  var str = String(value).trim();
  if (!str) return null;

  var isNegative = false;
  if (/^\(.*\)$/.test(str)) {
    isNegative = true;
    str = str.slice(1, -1).trim();
  }
  if (str.indexOf("-") !== -1) {
    isNegative = !isNegative;
  }

  // Strip currency symbols, letters, spaces, NBSP, signs
  str = str.replace(/[^0-9.,]/g, "");
  if (!str) return null;

  var lastDot = str.lastIndexOf(".");
  var lastComma = str.lastIndexOf(",");
  var normalized = str;

  if (lastDot !== -1 && lastComma !== -1) {
    // Both separators present: whichever appears last is the decimal separator
    if (lastComma > lastDot) {
      // European: 1.234,56
      normalized = str.replace(/\./g, "").replace(",", ".");
    } else {
      // US: 1,234.56
      normalized = str.replace(/,/g, "");
    }
  } else if (lastComma !== -1) {
    // Only comma(s) present
    var commaParts = str.split(",");
    if (commaParts.length === 2 && commaParts[1].length <= 2) {
      // Decimal comma: 1234,56 or 12,5
      normalized = commaParts[0] + "." + commaParts[1];
    } else if (commaParts.length >= 2 && commaParts[commaParts.length - 1].length === 3) {
      // Thousands comma: 1,234 or 1,234,567
      normalized = str.replace(/,/g, "");
    } else {
      // Fallback: treat last comma as decimal
      normalized = str.replace(/,/g, ".");
    }
  } else if (lastDot !== -1) {
    var dotParts = str.split(".");
    if (dotParts.length > 2) {
      // Multiple dots: European thousands e.g. 1.234.567
      normalized = str.replace(/\./g, "");
    } else if (dotParts.length === 2 && dotParts[1].length === 3 && dotParts[0].length <= 3) {
      // Ambiguous like 1.250 — treat as US decimal unless >1 dot; wait: 1.250 could be 1250 in EU
      // Standard accounting uses 2 decimals; if exactly 3 digits after single dot and integer part <=3,
      // keep as float (1.25) to avoid corrupting 1.250 USD, unless caller passed EU format with comma.
      normalized = str;
    }
  }

  var num = parseFloat(normalized);
  if (!isFinite(num)) return null;
  if (isNegative && num > 0) num = -num;
  return Math.round(num * 100) / 100;
}

/**
 * Parse dates from JS Date objects, Sheets serial numbers, ISO (YYYY-MM-DD),
 * EU (DD/MM/YYYY, DD-MM-YYYY, DD.MM.YYYY), and US (MM/DD/YYYY).
 * Returns a UTC midnight Date object, or null if invalid.
 */
function parseDate(value, dateFormat) {
  if (value === null || value === undefined || value === "") return null;
  var fmt = (dateFormat || "AUTO").toUpperCase();

  if (Object.prototype.toString.call(value) === "[object Date]") {
    if (isNaN(value.getTime())) return null;
    return new Date(Date.UTC(value.getUTCFullYear(), value.getUTCMonth(), value.getUTCDate()));
  }

  // Google Sheets / Excel serial date number (days since 1899-12-30)
  if (typeof value === "number" && isFinite(value) && value > 20000 && value < 80000) {
    var serialEpoch = Date.UTC(1899, 11, 30);
    var dSerial = new Date(serialEpoch + Math.floor(value) * 86400000);
    return new Date(Date.UTC(dSerial.getUTCFullYear(), dSerial.getUTCMonth(), dSerial.getUTCDate()));
  }

  var str = String(value).trim();
  if (!str) return null;

  // ISO format: YYYY-MM-DD or YYYY/MM/DD (with optional time)
  var isoMatch = /^(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})/.exec(str);
  if (isoMatch) {
    return buildUtcDate(parseInt(isoMatch[1], 10), parseInt(isoMatch[2], 10), parseInt(isoMatch[3], 10));
  }

  // Slash / dash / dot separated: AA/BB/YYYY or AA/BB/YY
  var sepMatch = /^(\d{1,2})[-\/.](\d{1,2})[-\/.](\d{2,4})/.exec(str);
  if (sepMatch) {
    var p1 = parseInt(sepMatch[1], 10);
    var p2 = parseInt(sepMatch[2], 10);
    var yr = parseInt(sepMatch[3], 10);
    if (yr < 100) yr += yr >= 70 ? 1900 : 2000;

    var day, month;
    if (p1 > 12 && p2 <= 12) {
      day = p1;
      month = p2;
    } else if (p2 > 12 && p1 <= 12) {
      month = p1;
      day = p2;
    } else if (fmt === "MDY") {
      month = p1;
      day = p2;
    } else {
      // Default DMY for AUTO and DMY (European/international standard)
      day = p1;
      month = p2;
    }
    return buildUtcDate(yr, month, day);
  }

  // Fallback native Date.parse for textual dates like "15 Mar 2026" or "Mar 15, 2026"
  var parsed = Date.parse(str);
  if (!isNaN(parsed)) {
    var dt = new Date(parsed);
    return new Date(Date.UTC(dt.getUTCFullYear(), dt.getUTCMonth(), dt.getUTCDate()));
  }

  return null;
}

function buildUtcDate(year, month, day) {
  if (month < 1 || month > 12 || day < 1 || day > 31) return null;
  var d = new Date(Date.UTC(year, month - 1, day));
  if (d.getUTCFullYear() !== year || d.getUTCMonth() !== month - 1 || d.getUTCDate() !== day) {
    return null;
  }
  return d;
}

function formatDateISO(dateObj) {
  if (!dateObj || isNaN(dateObj.getTime())) return "";
  var y = dateObj.getUTCFullYear();
  var m = String(dateObj.getUTCMonth() + 1);
  var d = String(dateObj.getUTCDate());
  if (m.length < 2) m = "0" + m;
  if (d.length < 2) d = "0" + d;
  return y + "-" + m + "-" + d;
}

function daysBetween(dateA, dateB) {
  if (!dateA || !dateB) return null;
  return Math.round((dateA.getTime() - dateB.getTime()) / 86400000);
}

/**
 * Normalize text for fuzzy counterparty & reference matching.
 */
function normalizeText(text) {
  if (text === null || text === undefined) return "";
  var s = String(text).toLowerCase();
  if (typeof s.normalize === "function") {
    s = s.normalize("NFD").replace(/[\u0300-\u036f]/g, "");
  }
  // Remove common legal suffixes and bank noise prefixes
  s = s.replace(/\b(lda|ltd|limited|llc|inc|corp|corporation|gmbh|sarl|sa|sas|bv|sl|unipessoal|payment|transfer|sepa|trf|pos|card|visa|mastercard|debit|credit|pag|pagamento|fatura|invoice|inv)\b/g, " ");
  s = s.replace(/[^a-z0-9\s]/g, " ");
  s = s.replace(/\s+/g, " ").trim();
  return s;
}

function normalizeRef(text) {
  if (text === null || text === undefined) return "";
  return String(text).toUpperCase().replace(/[^A-Z0-9]/g, "");
}

function levenshteinDistance(a, b) {
  if (a === b) return 0;
  if (!a.length) return b.length;
  if (!b.length) return a.length;

  var prev = [];
  var curr = [];
  var i, j;
  for (j = 0; j <= b.length; j++) prev[j] = j;

  for (i = 1; i <= a.length; i++) {
    curr[0] = i;
    for (j = 1; j <= b.length; j++) {
      var cost = a.charAt(i - 1) === b.charAt(j - 1) ? 0 : 1;
      curr[j] = Math.min(
        prev[j] + 1,
        curr[j - 1] + 1,
        prev[j - 1] + cost
      );
    }
    var tmp = prev;
    prev = curr;
    curr = tmp;
  }
  return prev[b.length];
}

/**
 * Combined normalized Levenshtein + token-overlap similarity score (0..100).
 */
function textSimilarity(rawA, rawB) {
  var a = normalizeText(rawA);
  var b = normalizeText(rawB);
  if (!a || !b) return 0;
  if (a === b) return 100;

  // Substring containment boost for short vendor names inside verbose bank lines
  if (a.length >= 4 && b.length >= 4 && (a.indexOf(b) !== -1 || b.indexOf(a) !== -1)) {
    var shorter = Math.min(a.length, b.length);
    var longer = Math.max(a.length, b.length);
    return Math.min(96, Math.round(78 + (shorter / longer) * 18));
  }

  var maxLen = Math.max(a.length, b.length);
  var levScore = Math.max(0, (1 - levenshteinDistance(a, b) / maxLen) * 100);

  var tokensA = a.split(" ").filter(function (t) { return t.length >= 2; });
  var tokensB = b.split(" ").filter(function (t) { return t.length >= 2; });
  var tokenScore = 0;

  if (tokensA.length > 0 && tokensB.length > 0) {
    var setB = {};
    var k;
    for (k = 0; k < tokensB.length; k++) setB[tokensB[k]] = true;
    var overlap = 0;
    for (k = 0; k < tokensA.length; k++) {
      if (setB[tokensA[k]]) {
        overlap++;
      } else {
        // Prefix match for truncated bank descriptors (e.g. "northw" -> "northwind")
        for (var m = 0; m < tokensB.length; m++) {
          if (tokensA[k].length >= 4 && tokensB[m].length >= 4 &&
              (tokensB[m].indexOf(tokensA[k]) === 0 || tokensA[k].indexOf(tokensB[m]) === 0)) {
            overlap += 0.85;
            break;
          }
        }
      }
    }
    var denom = Math.max(tokensA.length, tokensB.length);
    tokenScore = Math.min(100, (overlap / denom) * 100);
  }

  return Math.round(Math.max(levScore, tokenScore, levScore * 0.4 + tokenScore * 0.6));
}

/**
 * Check if a bank description matches an invoice counterparty via saved aliases.
 * aliases: Array of { bankPattern: string, invoiceName: string }
 */
function matchesVendorAlias(bankDesc, invoiceCounterparty, aliases) {
  if (!aliases || !aliases.length || !bankDesc || !invoiceCounterparty) return false;
  var bankLower = String(bankDesc).toLowerCase();
  var invNorm = normalizeText(invoiceCounterparty);
  var invLower = String(invoiceCounterparty).toLowerCase();

  for (var i = 0; i < aliases.length; i++) {
    var alias = aliases[i];
    if (!alias || !alias.bankPattern || !alias.invoiceName) continue;
    var pat = String(alias.bankPattern).trim().toLowerCase();
    var target = String(alias.invoiceName).trim().toLowerCase();
    var targetNorm = normalizeText(target);
    if (!pat || !target) continue;

    if (bankLower.indexOf(pat) !== -1) {
      if (invLower.indexOf(target) !== -1 || target.indexOf(invLower) !== -1 ||
          (invNorm && targetNorm && (invNorm === targetNorm || invNorm.indexOf(targetNorm) !== -1 || targetNorm.indexOf(invNorm) !== -1))) {
        return true;
      }
    }
  }
  return false;
}

/**
 * Check if reference/invoice ID matches explicitly or appears inside the bank description.
 */
function hasReferenceMatch(bankRow, invRow) {
  var invRef = normalizeRef(invRow.reference);
  if (!invRef || invRef.length < 3) return false;

  var bankRef = normalizeRef(bankRow.reference);
  if (bankRef && (bankRef === invRef || bankRef.indexOf(invRef) !== -1 || invRef.indexOf(bankRef) !== -1)) {
    return true;
  }

  var bankDescRef = normalizeRef(bankRow.description);
  if (bankDescRef && bankDescRef.indexOf(invRef) !== -1) {
    return true;
  }

  return false;
}

/**
 * Check whether two amounts are within configured fee tolerance (flat or %).
 */
function isWithinFeeTolerance(bankAmt, invAmt, cfg) {
  var diff = Math.abs(Math.abs(bankAmt) - Math.abs(invAmt));
  if (diff <= 0.005) return true;
  var flatOk = cfg.feeToleranceFlat > 0 && diff <= cfg.feeToleranceFlat + 0.0001;
  var pctLimit = Math.abs(invAmt) * (cfg.feeTolerancePct / 100);
  var pctOk = cfg.feeTolerancePct > 0 && diff <= pctLimit + 0.0001;
  return flatOk || pctOk;
}

/**
 * Auto-detect column indices from a header row (0-based).
 */
function detectColumns(headers) {
  var result = {
    dateCol: -1,
    descriptionCol: -1,
    amountCol: -1,
    referenceCol: -1
  };
  if (!headers || !headers.length) return result;

  var i, h;
  for (i = 0; i < headers.length; i++) {
    h = String(headers[i] || "").toLowerCase().trim();
    if (!h) continue;

    if (result.dateCol === -1 && /\b(date|data|dt|posted|booking|issue|due|value date|transaction date)\b/.test(h)) {
      result.dateCol = i;
    } else if (result.amountCol === -1 && /\b(amount|valor|total|montante|net|gross|debit|credit|price|sum|eur|usd|value)\b/.test(h)) {
      result.amountCol = i;
    } else if (result.referenceCol === -1 && /\b(ref|reference|invoice|fatura|inv|doc|number|num|id|nr|no\.?|code)\b/.test(h)) {
      result.referenceCol = i;
    } else if (result.descriptionCol === -1 && /\b(desc|description|descricao|descrição|memo|counterparty|vendor|client|customer|supplier|payee|merchant|name|nome|entidade|fornecedor|cliente|details)\b/.test(h)) {
      result.descriptionCol = i;
    }
  }

  // Fallback heuristics if any required column was not matched
  if (result.dateCol === -1 && headers.length >= 1) result.dateCol = 0;
  if (result.descriptionCol === -1 && headers.length >= 2) result.descriptionCol = result.dateCol === 1 ? 0 : 1;
  if (result.amountCol === -1 && headers.length >= 3) {
    result.amountCol = headers.length - 1;
    if (result.amountCol === result.referenceCol && headers.length >= 3) {
      result.amountCol = headers.length - 2;
    }
  }

  return result;
}

/**
 * Normalize raw 2D sheet rows (excluding header row) into structured records.
 */
function normalizeRecords(rows, mapping, dateFormat, startRowNumber) {
  var records = [];
  var baseRow = startRowNumber || 2;
  if (!rows || !rows.length) return records;

  for (var i = 0; i < rows.length; i++) {
    var row = rows[i];
    if (!row || !row.length) continue;

    var rawDate = mapping.dateCol >= 0 ? row[mapping.dateCol] : "";
    var rawDesc = mapping.descriptionCol >= 0 ? row[mapping.descriptionCol] : "";
    var rawAmt = mapping.amountCol >= 0 ? row[mapping.amountCol] : "";
    var rawRef = mapping.referenceCol >= 0 ? row[mapping.referenceCol] : "";

    var amt = parseAmount(rawAmt);
    var dt = parseDate(rawDate, dateFormat);
    var desc = rawDesc !== null && rawDesc !== undefined ? String(rawDesc).trim() : "";
    var ref = rawRef !== null && rawRef !== undefined ? String(rawRef).trim() : "";

    // Skip completely empty or malformed rows with no valid amount
    if (amt === null || amt === 0) continue;

    records.push({
      rowNumber: baseRow + i,
      date: dt,
      dateStr: formatDateISO(dt),
      description: desc,
      amount: amt,
      absAmount: Math.round(Math.abs(amt) * 100) / 100,
      reference: ref
    });
  }
  return records;
}

/**
 * Detect suspect duplicates within a single list of records:
 * Same amount (within 0.005) + date within ±1 day + similar description (>= 70% or identical).
 */
function detectDuplicates(records, sourceLabel) {
  var duplicates = [];
  for (var i = 0; i < records.length; i++) {
    for (var j = i + 1; j < records.length; j++) {
      var a = records[i];
      var b = records[j];
      if (Math.abs(a.absAmount - b.absAmount) > 0.005) continue;

      var dayDiff = daysBetween(a.date, b.date);
      if (dayDiff !== null && Math.abs(dayDiff) > 1) continue;

      var sim = (a.description === b.description)
        ? 100
        : textSimilarity(a.description, b.description);

      if (sim >= 70) {
        duplicates.push({
          source: sourceLabel,
          rowA: a.rowNumber,
          rowB: b.rowNumber,
          amount: a.amount,
          dateA: a.dateStr,
          dateB: b.dateStr,
          descriptionA: a.description,
          descriptionB: b.description,
          similarity: sim
        });
      }
    }
  }
  return duplicates;
}

/**
 * Find subset of candidate items (size 2..maxItems) whose absAmount sums to targetAmount within tolerance.
 */
function findSubsetSum(candidates, targetAmount, tolerance, maxItems) {
  var maxLen = maxItems || 4;
  var best = null;
  var bestDiff = Infinity;
  // Cap search pool to keep execution fast in Apps Script
  var pool = candidates.slice(0, 35);

  function backtrack(startIdx, chosen, currentSum) {
    if (chosen.length >= 2) {
      var diff = Math.abs(currentSum - targetAmount);
      if (diff <= tolerance + 0.0001 && diff < bestDiff) {
        bestDiff = diff;
        best = chosen.slice();
        if (diff <= 0.005) return true;
      }
    }
    if (chosen.length >= maxLen) return false;

    for (var i = startIdx; i < pool.length; i++) {
      var nextSum = Math.round((currentSum + pool[i].absAmount) * 100) / 100;
      if (nextSum > targetAmount + tolerance + 0.01) continue;
      chosen.push(pool[i]);
      var exact = backtrack(i + 1, chosen, nextSum);
      chosen.pop();
      if (exact) return true;
    }
    return false;
  }

  backtrack(0, [], 0);
  return best;
}

/**
 * Run the full 5-pass reconciliation engine.
 */
function reconcileData(input) {
  var cfg = {};
  var key;
  for (key in DEFAULT_CONFIG) {
    if (Object.prototype.hasOwnProperty.call(DEFAULT_CONFIG, key)) {
      cfg[key] = (input.config && input.config[key] !== undefined) ? input.config[key] : DEFAULT_CONFIG[key];
    }
  }

  var aliases = input.aliases || [];
  var allBankRecords = normalizeRecords(input.bankRows || [], input.bankMapping || {}, cfg.dateFormat, 2);
  var invoiceRecords = normalizeRecords(input.invoiceRows || [], input.invoiceMapping || {}, cfg.dateFormat, 2);

  var freeTierLimitReached = false;
  var skippedBankRows = 0;
  var bankRecords = allBankRecords;

  if (!cfg.isPro && allBankRecords.length > cfg.maxFreeRows) {
    freeTierLimitReached = true;
    skippedBankRows = allBankRecords.length - cfg.maxFreeRows;
    bankRecords = allBankRecords.slice(0, cfg.maxFreeRows);
  }

  var matchedBank = {};
  var matchedInv = {};
  var matches = [];

  function recordMatch(bankList, invList, matchType, confidence, notes) {
    var bankRowsStr = bankList.map(function (b) { return "Row " + b.rowNumber; }).join(", ");
    var invRowsStr = invList.map(function (v) { return "Row " + v.rowNumber; }).join(", ");
    var bankSum = Math.round(bankList.reduce(function (s, b) { return s + b.absAmount; }, 0) * 100) / 100;
    var invSum = Math.round(invList.reduce(function (s, v) { return s + v.absAmount; }, 0) * 100) / 100;
    var feeDiff = Math.round((bankSum - invSum) * 100) / 100;
    var dayDiff = (bankList.length === 1 && invList.length === 1)
      ? daysBetween(bankList[0].date, invList[0].date)
      : null;

    var counterparty = invList.map(function (v) { return v.description || v.reference; }).join(" + ");

    matches.push({
      bankRow: bankRowsStr,
      invoiceRow: invRowsStr,
      bankRowNumbers: bankList.map(function (b) { return b.rowNumber; }),
      invoiceRowNumbers: invList.map(function (v) { return v.rowNumber; }),
      matchType: matchType,
      confidence: Math.round(confidence),
      bankAmount: bankSum,
      invoiceAmount: invSum,
      feeDiff: feeDiff,
      dateDiff: dayDiff,
      counterparty: counterparty,
      bankDescription: bankList.map(function (b) { return b.description; }).join(" + "),
      notes: notes || ""
    });

    bankList.forEach(function (b) { matchedBank[b.rowNumber] = true; });
    invList.forEach(function (v) { matchedInv[v.rowNumber] = true; });
  }

  // PASS 1: Exact Match (exact amount + date within window, prioritizing reference/alias/counterparty)
  var i, j;
  for (i = 0; i < bankRecords.length; i++) {
    var b1 = bankRecords[i];
    if (matchedBank[b1.rowNumber]) continue;

    var bestInv1 = null;
    var bestScore1 = -1;
    var bestType1 = "EXACT";

    for (j = 0; j < invoiceRecords.length; j++) {
      var v1 = invoiceRecords[j];
      if (matchedInv[v1.rowNumber]) continue;

      if (Math.abs(b1.absAmount - v1.absAmount) > 0.005) continue;

      var dDiff1 = daysBetween(b1.date, v1.date);
      var refHit1 = hasReferenceMatch(b1, v1);
      var aliasHit1 = matchesVendorAlias(b1.description, v1.description, aliases);

      // Allow wider date window only if exact reference matches
      if (dDiff1 !== null && Math.abs(dDiff1) > cfg.dateWindowDays && !refHit1) continue;

      var sim1 = aliasHit1 ? 100 : textSimilarity(b1.description, v1.description);
      var datePenalty1 = dDiff1 !== null ? Math.min(10, Math.abs(dDiff1) * 1.5) : 5;
      var score1 = 88 - datePenalty1 + (refHit1 ? 12 : 0) + (aliasHit1 ? 10 : sim1 * 0.1);
      if (score1 > 100) score1 = 100;

      if (score1 > bestScore1) {
        bestScore1 = score1;
        bestInv1 = v1;
        bestType1 = refHit1 ? "EXACT_REF" : (aliasHit1 ? "EXACT_ALIAS" : "EXACT");
      }
    }

    if (bestInv1) {
      recordMatch([b1], [bestInv1], bestType1, bestScore1, bestType1 === "EXACT_REF" ? "Exact amount & invoice reference" : "Exact amount within date window");
    }
  }

  // PASS 2: Alias & Fee-Tolerance Match (amount within fee tolerance + date within window + alias/ref/counterparty)
  for (i = 0; i < bankRecords.length; i++) {
    var b2 = bankRecords[i];
    if (matchedBank[b2.rowNumber]) continue;

    var bestInv2 = null;
    var bestScore2 = -1;
    var bestType2 = "FEE_TOLERANCE";
    var bestNote2 = "";

    for (j = 0; j < invoiceRecords.length; j++) {
      var v2 = invoiceRecords[j];
      if (matchedInv[v2.rowNumber]) continue;

      if (!isWithinFeeTolerance(b2.absAmount, v2.absAmount, cfg)) continue;

      var dDiff2 = daysBetween(b2.date, v2.date);
      var refHit2 = hasReferenceMatch(b2, v2);
      var aliasHit2 = matchesVendorAlias(b2.description, v2.description, aliases);

      if (dDiff2 !== null && Math.abs(dDiff2) > cfg.dateWindowDays && !refHit2 && !aliasHit2) continue;

      var sim2 = aliasHit2 ? 100 : textSimilarity(b2.description, v2.description);
      // Require either ref match, alias match, or reasonable counterparty similarity when amount differs
      if (!refHit2 && !aliasHit2 && sim2 < Math.min(45, cfg.minFuzzyScore)) continue;

      var feeAbs = Math.abs(b2.absAmount - v2.absAmount);
      var feePct = v2.absAmount > 0 ? (feeAbs / v2.absAmount) * 100 : 0;
      var score2 = 76 + (refHit2 ? 14 : 0) + (aliasHit2 ? 14 : sim2 * 0.16) - Math.min(10, feePct * 2);
      if (score2 > 98) score2 = 98;

      if (score2 > bestScore2) {
        bestScore2 = score2;
        bestInv2 = v2;
        bestType2 = aliasHit2 ? (feeAbs <= 0.005 ? "ALIAS" : "ALIAS_FEE") : "FEE_TOLERANCE";
        bestNote2 = feeAbs <= 0.005
          ? "Matched via saved vendor alias"
          : "Fee diff " + (b2.absAmount - v2.absAmount).toFixed(2) + " (" + feePct.toFixed(1) + "%)";
      }
    }

    if (bestInv2) {
      recordMatch([b2], [bestInv2], bestType2, bestScore2, bestNote2);
    }
  }

  // PASS 3: Fuzzy Counterparty Match (wider date window up to 3x or 21 days when counterparty >= minFuzzyScore or alias matches)
  var fuzzyDateWindow = Math.max(cfg.dateWindowDays * 3, 21);
  for (i = 0; i < bankRecords.length; i++) {
    var b3 = bankRecords[i];
    if (matchedBank[b3.rowNumber]) continue;

    var bestInv3 = null;
    var bestScore3 = -1;
    var bestType3 = "FUZZY";
    var bestSim3 = 0;

    for (j = 0; j < invoiceRecords.length; j++) {
      var v3 = invoiceRecords[j];
      if (matchedInv[v3.rowNumber]) continue;

      if (!isWithinFeeTolerance(b3.absAmount, v3.absAmount, cfg)) continue;

      var dDiff3 = daysBetween(b3.date, v3.date);
      if (dDiff3 !== null && Math.abs(dDiff3) > fuzzyDateWindow) continue;

      var aliasHit3 = matchesVendorAlias(b3.description, v3.description, aliases);
      var sim3 = aliasHit3 ? 100 : textSimilarity(b3.description, v3.description);

      if (!aliasHit3 && sim3 < cfg.minFuzzyScore) continue;

      var exactAmtBonus = Math.abs(b3.absAmount - v3.absAmount) <= 0.005 ? 8 : 0;
      var score3 = Math.min(95, Math.round(sim3 * 0.78 + exactAmtBonus + (aliasHit3 ? 12 : 0)));

      if (score3 > bestScore3) {
        bestScore3 = score3;
        bestInv3 = v3;
        bestType3 = aliasHit3 ? "ALIAS" : "FUZZY";
        bestSim3 = sim3;
      }
    }

    if (bestInv3) {
      recordMatch([b3], [bestInv3], bestType3, bestScore3, bestType3 === "ALIAS" ? "Matched via saved vendor alias" : "Fuzzy counterparty match (" + bestSim3 + "%)");
    }
  }

  // PASS 4: Partial / Split Payment Detection
  if (cfg.enableSplitDetection) {
    // 4a: Multiple bank rows summing to 1 invoice (partial payments / installments)
    var splitWindow = Math.max(cfg.dateWindowDays * 4, 30);
    for (j = 0; j < invoiceRecords.length; j++) {
      var inv4 = invoiceRecords[j];
      if (matchedInv[inv4.rowNumber]) continue;

      var bankCandidates = [];
      for (i = 0; i < bankRecords.length; i++) {
        var b4 = bankRecords[i];
        if (matchedBank[b4.rowNumber]) continue;
        if (b4.absAmount >= inv4.absAmount - 0.01) continue;
        var dd4 = daysBetween(b4.date, inv4.date);
        if (dd4 !== null && Math.abs(dd4) > splitWindow) continue;
        bankCandidates.push(b4);
      }

      if (bankCandidates.length >= 2) {
        var tol4 = Math.max(0.01, Math.min(cfg.feeToleranceFlat, inv4.absAmount * (cfg.feeTolerancePct / 100)));
        var bankSubset = findSubsetSum(bankCandidates, inv4.absAmount, tol4, 4);
        if (bankSubset) {
          recordMatch(bankSubset, [inv4], "SPLIT_BANK", 82, bankSubset.length + " bank rows sum to 1 invoice");
        }
      }
    }

    // 4b: 1 lump bank payout summing to 2+ invoices
    for (i = 0; i < bankRecords.length; i++) {
      var bank4 = bankRecords[i];
      if (matchedBank[bank4.rowNumber]) continue;

      var invCandidates = [];
      for (j = 0; j < invoiceRecords.length; j++) {
        var v4 = invoiceRecords[j];
        if (matchedInv[v4.rowNumber]) continue;
        if (v4.absAmount >= bank4.absAmount - 0.01) continue;
        var dd4b = daysBetween(bank4.date, v4.date);
        if (dd4b !== null && Math.abs(dd4b) > splitWindow) continue;
        invCandidates.push(v4);
      }

      if (invCandidates.length >= 2) {
        var tol4b = Math.max(0.01, Math.min(cfg.feeToleranceFlat, bank4.absAmount * (cfg.feeTolerancePct / 100)));
        var invSubset = findSubsetSum(invCandidates, bank4.absAmount, tol4b, 4);
        if (invSubset) {
          recordMatch([bank4], invSubset, "SPLIT_INVOICE", 82, "1 bank payout covers " + invSubset.length + " invoices");
        }
      }
    }
  }

  // PASS 5: Suspect Duplicate Detection
  var duplicates = [];
  if (cfg.enableDuplicateDetection) {
    duplicates = detectDuplicates(bankRecords, "Bank").concat(detectDuplicates(invoiceRecords, "Invoice"));
  }

  // Build Unmatched lists with nearest candidate suggestions
  var unmatchedBank = [];
  var unmatchedInvoices = [];

  for (i = 0; i < bankRecords.length; i++) {
    if (!matchedBank[bankRecords[i].rowNumber]) unmatchedBank.push(bankRecords[i]);
  }
  for (j = 0; j < invoiceRecords.length; j++) {
    if (!matchedInv[invoiceRecords[j].rowNumber]) unmatchedInvoices.push(invoiceRecords[j]);
  }

  var unmatchedBankWithHints = unmatchedBank.map(function (b) {
    return {
      rowNumber: b.rowNumber,
      dateStr: b.dateStr,
      description: b.description,
      amount: b.amount,
      reference: b.reference,
      suggestion: findNearestCandidate(b, unmatchedInvoices, aliases)
    };
  });

  var unmatchedInvoicesWithHints = unmatchedInvoices.map(function (v) {
    return {
      rowNumber: v.rowNumber,
      dateStr: v.dateStr,
      description: v.description,
      amount: v.amount,
      reference: v.reference,
      suggestion: findNearestCandidate(v, unmatchedBank, aliases)
    };
  });

  var totalReconciledValue = Math.round(
    matches.reduce(function (sum, m) { return sum + m.invoiceAmount; }, 0) * 100
  ) / 100;

  var summary = {
    bankRowsTotal: allBankRecords.length,
    bankRowsProcessed: bankRecords.length,
    invoiceRowsTotal: invoiceRecords.length,
    matchedCount: matches.length,
    unmatchedBankCount: unmatchedBankWithHints.length,
    unmatchedInvoiceCount: unmatchedInvoicesWithHints.length,
    suspectDuplicatesCount: duplicates.length,
    totalReconciledValue: totalReconciledValue,
    freeTierLimitReached: freeTierLimitReached,
    skippedBankRows: skippedBankRows,
    rulesSummary: "±" + cfg.dateWindowDays + "d | Fee ≤" + cfg.feeTolerancePct + "% / " + cfg.feeToleranceFlat + " | Fuzzy ≥" + cfg.minFuzzyScore + "%"
  };

  return {
    matches: matches,
    unmatchedBank: unmatchedBankWithHints,
    unmatchedInvoices: unmatchedInvoicesWithHints,
    duplicates: duplicates,
    summary: summary
  };
}

function findNearestCandidate(record, candidates, aliases) {
  if (!candidates || !candidates.length) return "No open candidates";
  var best = null;
  var bestDist = Infinity;

  for (var i = 0; i < candidates.length; i++) {
    var c = candidates[i];
    var amtDiff = Math.abs(record.absAmount - c.absAmount);
    var sim = matchesVendorAlias(record.description, c.description, aliases)
      ? 100
      : textSimilarity(record.description, c.description);
    var rank = amtDiff - (sim * 0.5);
    if (rank < bestDist) {
      bestDist = rank;
      best = { candidate: c, amtDiff: amtDiff, sim: sim };
    }
  }

  if (!best) return "No close candidate";
  return "Row " + best.candidate.rowNumber + " (" + best.candidate.description + ", diff " + best.amtDiff.toFixed(2) + ", sim " + best.sim + "%)";
}

/**
 * Format reconciliation results into 2D arrays ready to write to Google Sheets.
 */
function buildOutputTables(result, meta) {
  var matchedHeaders = [
    "Bank Row", "Invoice Row", "Match Type", "Confidence %",
    "Bank Amount", "Invoice Amount", "Fee / Diff", "Date Diff (Days)", "Counterparty", "Notes"
  ];
  var matchedRows = [matchedHeaders].concat(result.matches.map(function (m) {
    return [
      m.bankRow,
      m.invoiceRow,
      m.matchType,
      m.confidence + "%",
      m.bankAmount,
      m.invoiceAmount,
      m.feeDiff,
      m.dateDiff === null ? "" : m.dateDiff,
      m.counterparty,
      m.notes
    ];
  }));

  var unmatchedRows = [
    ["SECTION", "Row", "Date", "Description / Counterparty", "Amount", "Reference", "Nearest Candidate"]
  ];
  unmatchedRows.push(["--- UNMATCHED BANK TRANSACTIONS (" + result.unmatchedBank.length + ") ---", "", "", "", "", "", ""]);
  result.unmatchedBank.forEach(function (u) {
    unmatchedRows.push(["Bank", "Row " + u.rowNumber, u.dateStr, u.description, u.amount, u.reference, u.suggestion]);
  });
  unmatchedRows.push(["", "", "", "", "", "", ""]);
  unmatchedRows.push(["--- UNMATCHED INVOICES (" + result.unmatchedInvoices.length + ") ---", "", "", "", "", "", ""]);
  result.unmatchedInvoices.forEach(function (u) {
    unmatchedRows.push(["Invoice", "Row " + u.rowNumber, u.dateStr, u.description, u.amount, u.reference, u.suggestion]);
  });

  if (result.duplicates.length > 0) {
    unmatchedRows.push(["", "", "", "", "", "", ""]);
    unmatchedRows.push(["--- SUSPECT DUPLICATES (" + result.duplicates.length + ") ---", "", "", "", "", "", ""]);
    result.duplicates.forEach(function (d) {
      unmatchedRows.push([
        "Duplicate (" + d.source + ")",
        "Row " + d.rowA + " & Row " + d.rowB,
        d.dateA + " / " + d.dateB,
        d.descriptionA,
        d.amount,
        "",
        "Similarity " + d.similarity + "%"
      ]);
    });
  }

  var auditHeader = [
    "Run Timestamp (UTC)", "Session / User", "Bank Sheet", "Invoice Sheet",
    "Rules Used", "Matched Count", "Unmatched Bank", "Unmatched Invoices",
    "Total Reconciled Value", "Suspect Duplicates"
  ];
  var auditEntry = [
    (meta && meta.timestampUtc) || new Date().toISOString(),
    (meta && meta.userLabel) || "Active User",
    (meta && meta.bankSheet) || "",
    (meta && meta.invoiceSheet) || "",
    result.summary.rulesSummary,
    result.summary.matchedCount,
    result.summary.unmatchedBankCount,
    result.summary.unmatchedInvoiceCount,
    result.summary.totalReconciledValue,
    result.summary.suspectDuplicatesCount
  ];

  return {
    matchedRows: matchedRows,
    unmatchedRows: unmatchedRows,
    auditHeader: auditHeader,
    auditEntry: auditEntry
  };
}

if (typeof module !== "undefined" && module.exports) {
  module.exports = {
    MATCHLEDGER_FREE_ROW_LIMIT: MATCHLEDGER_FREE_ROW_LIMIT,
    DEFAULT_CONFIG: DEFAULT_CONFIG,
    parseAmount: parseAmount,
    parseDate: parseDate,
    formatDateISO: formatDateISO,
    daysBetween: daysBetween,
    normalizeText: normalizeText,
    textSimilarity: textSimilarity,
    matchesVendorAlias: matchesVendorAlias,
    detectColumns: detectColumns,
    normalizeRecords: normalizeRecords,
    detectDuplicates: detectDuplicates,
    reconcileData: reconcileData,
    buildOutputTables: buildOutputTables
  };
}

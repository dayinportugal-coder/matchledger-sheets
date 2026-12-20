/**
 * MatchLedger — Google Sheets Add-on Host & Gumroad License Verification
 * Vendor: Pedro Carvalho Apps | Support: dayinportugal@gmail.com
 */

// Configure with your Gumroad product ID after creating the MatchLedger Pro product on Gumroad.
var GUMROAD_PRODUCT_ID = "REPLACE_WITH_GUMROAD_PRODUCT_ID";
var GUMROAD_UPGRADE_URL = "https://netmend.gumroad.com/l/matchledger-pro";
var LICENSE_CACHE_TTL_MS = 24 * 60 * 60 * 1000; // 24 hours

var PROP_LICENSE_KEY = "MATCHLEDGER_LICENSE_KEY";
var PROP_LICENSE_STATUS = "MATCHLEDGER_LICENSE_STATUS";
var PROP_LICENSE_PLAN = "MATCHLEDGER_LICENSE_PLAN";
var PROP_LICENSE_CHECKED_AT = "MATCHLEDGER_LICENSE_CHECKED_AT";

var SHEET_MATCHED = "MatchLedger_Matched";
var SHEET_UNMATCHED = "MatchLedger_Unmatched";
var SHEET_AUDIT = "MatchLedger_Audit";
var SHEET_RULES = "_MatchLedger_Rules";

function onInstall(e) {
  onOpen(e);
}

function onOpen(e) {
  SpreadsheetApp.getUi()
    .createAddonMenu()
    .addItem("Open Reconciliation Sidebar", "showSidebar")
    .addItem("Create Sample Demo Sheets", "createSampleDataFromMenu")
    .addSeparator()
    .addItem("Manage License", "showLicenseSidebar")
    .addToUi();
}

function showSidebar() {
  var html = HtmlService.createHtmlOutputFromFile("Sidebar")
    .setTitle("MatchLedger")
    .setWidth(300);
  SpreadsheetApp.getUi().showSidebar(html);
}

function showLicenseSidebar() {
  var template = HtmlService.createTemplateFromFile("Sidebar");
  template.initialTab = "license";
  var html = template.evaluate()
    .setTitle("MatchLedger")
    .setWidth(300);
  SpreadsheetApp.getUi().showSidebar(html);
}

function createSampleDataFromMenu() {
  var res = createSampleData();
  SpreadsheetApp.getUi().alert(
    "MatchLedger Sample Data Ready",
    "Created '" + res.bankSheet + "' and '" + res.invoiceSheet + "'. Open Extensions -> MatchLedger -> Open Reconciliation Sidebar to run a reconciliation.",
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

/**
 * Return active spreadsheet sheets, header columns, auto-detected column mappings,
 * saved vendor aliases, and current license status.
 */
function getSpreadsheetContext() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheets = ss.getSheets();
  var sheetMeta = [];

  for (var i = 0; i < sheets.length; i++) {
    var sh = sheets[i];
    var name = sh.getName();
    if (name === SHEET_RULES || name === SHEET_MATCHED || name === SHEET_UNMATCHED || name === SHEET_AUDIT) {
      continue;
    }
    var lastCol = Math.min(sh.getLastColumn(), 40);
    var lastRow = sh.getLastRow();
    var headers = [];
    if (lastCol > 0 && lastRow > 0) {
      headers = sh.getRange(1, 1, 1, lastCol).getDisplayValues()[0];
    }
    sheetMeta.push({
      name: name,
      rowCount: Math.max(0, lastRow - 1),
      headers: headers,
      detected: detectColumns(headers)
    });
  }

  return {
    spreadsheetName: ss.getName(),
    sheets: sheetMeta,
    aliases: getVendorAliases(),
    license: getLicenseStatus(),
    upgradeUrl: GUMROAD_UPGRADE_URL,
    freeRowLimit: MATCHLEDGER_FREE_ROW_LIMIT
  };
}

/**
 * Navigate user directly to a generated output sheet from the sidebar.
 */
function navigateToSheet(sheetName) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(sheetName);
  if (sheet) {
    ss.setActiveSheet(sheet);
    return { ok: true, sheetName: sheetName };
  }
  return { ok: false, error: "Sheet not found: " + sheetName };
}

/**
 * Run reconciliation across selected bank & invoice sheets and write output tabs.
 */
function runReconciliation(config) {
  if (!config || !config.bankSheet || !config.invoiceSheet) {
    throw new Error("Please select both a Bank Statement sheet and an Invoices sheet.");
  }
  if (config.bankSheet === config.invoiceSheet) {
    throw new Error("Bank Statement sheet and Invoices sheet must be different tabs.");
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var bankSh = ss.getSheetByName(config.bankSheet);
  var invSh = ss.getSheetByName(config.invoiceSheet);

  if (!bankSh) throw new Error("Bank sheet not found: " + config.bankSheet);
  if (!invSh) throw new Error("Invoice sheet not found: " + config.invoiceSheet);

  var bankLastRow = bankSh.getLastRow();
  var bankLastCol = bankSh.getLastColumn();
  var invLastRow = invSh.getLastRow();
  var invLastCol = invSh.getLastColumn();

  var bankRows = (bankLastRow >= 2 && bankLastCol >= 1)
    ? bankSh.getRange(2, 1, bankLastRow - 1, bankLastCol).getValues()
    : [];
  var invoiceRows = (invLastRow >= 2 && invLastCol >= 1)
    ? invSh.getRange(2, 1, invLastRow - 1, invLastCol).getValues()
    : [];

  var license = getLicenseStatus();
  var aliases = getVendorAliases();

  var result = reconcileData({
    bankRows: bankRows,
    invoiceRows: invoiceRows,
    bankMapping: config.bankMapping,
    invoiceMapping: config.invoiceMapping,
    aliases: aliases,
    config: {
      dateWindowDays: Number(config.dateWindowDays) >= 0 ? Number(config.dateWindowDays) : 5,
      feeTolerancePct: Number(config.feeTolerancePct) >= 0 ? Number(config.feeTolerancePct) : 3.0,
      feeToleranceFlat: Number(config.feeToleranceFlat) >= 0 ? Number(config.feeToleranceFlat) : 5.0,
      minFuzzyScore: Number(config.minFuzzyScore) >= 0 ? Number(config.minFuzzyScore) : 60,
      enableSplitDetection: config.enableSplitDetection !== false,
      enableDuplicateDetection: config.enableDuplicateDetection !== false,
      dateFormat: config.dateFormat || "AUTO",
      isPro: license.active === true,
      maxFreeRows: MATCHLEDGER_FREE_ROW_LIMIT
    }
  });

  var userLabel = "Sheets User";
  try {
    var activeEmail = Session.getActiveUser().getEmail();
    if (activeEmail) userLabel = activeEmail;
  } catch (err) {
    // spreadsheets.currentonly does not expose user email; keep generic label
  }

  var tables = buildOutputTables(result, {
    timestampUtc: new Date().toISOString(),
    userLabel: userLabel,
    bankSheet: config.bankSheet,
    invoiceSheet: config.invoiceSheet
  });

  writeStyledOutputSheet(ss, SHEET_MATCHED, tables.matchedRows, "#E8F0FE", "#1967D2");
  writeStyledOutputSheet(ss, SHEET_UNMATCHED, tables.unmatchedRows, "#FEF7E0", "#B06000");
  appendAuditRow(ss, SHEET_AUDIT, tables.auditHeader, tables.auditEntry);

  return {
    summary: result.summary,
    sheets: {
      matched: SHEET_MATCHED,
      unmatched: SHEET_UNMATCHED,
      audit: SHEET_AUDIT
    },
    license: license
  };
}

function writeStyledOutputSheet(ss, sheetName, rows, headerBg, headerFg) {
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  } else {
    sheet.clear();
  }

  if (!rows || !rows.length) return;
  var numRows = rows.length;
  var numCols = rows[0].length;

  sheet.getRange(1, 1, numRows, numCols).setValues(rows);
  sheet.setFrozenRows(1);

  var headerRange = sheet.getRange(1, 1, 1, numCols);
  headerRange
    .setBackground(headerBg)
    .setFontColor(headerFg)
    .setFontWeight("bold")
    .setFontFamily("Roboto")
    .setFontSize(10);

  if (numRows > 1) {
    sheet.getRange(2, 1, numRows - 1, numCols)
      .setFontFamily("Roboto")
      .setFontSize(10)
      .setVerticalAlignment("middle");
  }

  sheet.autoResizeColumns(1, numCols);
}

function appendAuditRow(ss, sheetName, headerRow, entryRow) {
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    sheet.getRange(1, 1, 1, headerRow.length).setValues([headerRow]);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, headerRow.length)
      .setBackground("#F1F3F4")
      .setFontColor("#202124")
      .setFontWeight("bold")
      .setFontFamily("Roboto")
      .setFontSize(10);
  }

  var nextRow = Math.max(2, sheet.getLastRow() + 1);
  sheet.getRange(nextRow, 1, 1, entryRow.length).setValues([entryRow]);
  sheet.getRange(nextRow, 1, 1, entryRow.length)
    .setFontFamily("Roboto")
    .setFontSize(10);
  sheet.autoResizeColumns(1, headerRow.length);
}

/**
 * Vendor alias rules persisted in hidden _MatchLedger_Rules sheet.
 */
function ensureRulesSheet(ss) {
  var sheet = ss.getSheetByName(SHEET_RULES);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_RULES);
    sheet.getRange(1, 1, 1, 3).setValues([["Bank Pattern", "Invoice Counterparty", "Created At (UTC)"]]);
    sheet.setFrozenRows(1);
    sheet.hideSheet();
  }
  return sheet;
}

function getVendorAliases() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_RULES);
  if (!sheet || sheet.getLastRow() < 2) return [];

  var vals = sheet.getRange(2, 1, sheet.getLastRow() - 1, 3).getValues();
  var aliases = [];
  for (var i = 0; i < vals.length; i++) {
    var bp = String(vals[i][0] || "").trim();
    var inv = String(vals[i][1] || "").trim();
    if (bp && inv) {
      aliases.push({
        bankPattern: bp,
        invoiceName: inv,
        createdAt: String(vals[i][2] || "")
      });
    }
  }
  return aliases;
}

function saveVendorAlias(bankPattern, invoiceName) {
  var bp = String(bankPattern || "").trim();
  var inv = String(invoiceName || "").trim();
  if (!bp || !inv) {
    throw new Error("Both Bank Pattern and Invoice Counterparty are required.");
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ensureRulesSheet(ss);
  var existing = getVendorAliases();

  // Update if pattern already exists (case-insensitive)
  for (var i = 0; i < existing.length; i++) {
    if (existing[i].bankPattern.toLowerCase() === bp.toLowerCase()) {
      sheet.getRange(i + 2, 1, 1, 3).setValues([[bp, inv, new Date().toISOString()]]);
      return getVendorAliases();
    }
  }

  sheet.appendRow([bp, inv, new Date().toISOString()]);
  return getVendorAliases();
}

function deleteVendorAlias(bankPattern) {
  var bp = String(bankPattern || "").trim().toLowerCase();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_RULES);
  if (!sheet || sheet.getLastRow() < 2) return [];

  var vals = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues();
  for (var i = vals.length - 1; i >= 0; i--) {
    if (String(vals[i][0] || "").trim().toLowerCase() === bp) {
      sheet.deleteRow(i + 2);
    }
  }
  return getVendorAliases();
}

/**
 * Generate realistic European B2B sample sheets for 1-click onboarding & Google review.
 */
function createSampleData() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var bankName = "Bank_Statement_Sample";
  var invName = "Invoices_Sample";

  var bankData = [
    ["Date", "Description", "Reference", "Amount (EUR)"],
    ["02/03/2026", "SEPA TRF ACME STUDIO LTD", "INV-2026-101", "1.450,00 €"],
    ["04/03/2026", "STRIPE PAYOUT NORTHWIND CLOUD", "NW-8842", "971,00 €"],
    ["05/03/2026", "AMZN MKTP LU AWS SERVICES", "AWS-MAR", "320,50 €"],
    ["07/03/2026", "TRF DAVID SANTOS CONSULTING PART 1", "DS-204", "600,00 €"],
    ["09/03/2026", "TRF DAVID SANTOS CONSULTING PART 2", "DS-204", "600,00 €"],
    ["11/03/2026", "SEPA LISBON DESIGN LAB", "", "890,00 €"],
    ["11/03/2026", "SEPA LISBON DESIGN LAB", "", "890,00 €"],
    ["14/03/2026", "BANK FEE MONTHLY ACCOUNT", "FEE-03", "18,50 €"]
  ];

  var invData = [
    ["Issue Date", "Counterparty", "Invoice Number", "Total Amount"],
    ["01/03/2026", "Acme Studio Ltd", "INV-2026-101", "1.450,00 €"],
    ["02/03/2026", "Northwind Cloud BV", "NW-8842", "1.000,00 €"],
    ["04/03/2026", "Amazon Web Services", "AWS-2026-03", "320,50 €"],
    ["05/03/2026", "David Santos Consulting", "DS-204", "1.200,00 €"],
    ["10/03/2026", "Lisbon Design Lab Lda", "LDL-512", "890,00 €"],
    ["15/03/2026", "Porto Logistics SA", "PL-908", "2.150,00 €"]
  ];

  writeSampleSheet(ss, bankName, bankData);
  writeSampleSheet(ss, invName, invData);
  saveVendorAlias("AMZN MKTP LU", "Amazon Web Services");

  ss.setActiveSheet(ss.getSheetByName(bankName));
  return {
    bankSheet: bankName,
    invoiceSheet: invName
  };
}

function writeSampleSheet(ss, name, rows) {
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
  } else {
    sh.clear();
  }
  sh.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
  sh.setFrozenRows(1);
  sh.getRange(1, 1, 1, rows[0].length)
    .setBackground("#F1F3F4")
    .setFontWeight("bold")
    .setFontFamily("Roboto")
    .setFontSize(10);
  sh.autoResizeColumns(1, rows[0].length);
}

/**
 * Gumroad License Verification with 24h UserProperties caching and offline/error resilience.
 * Never logs license keys.
 */
function getLicenseStatus() {
  var props = PropertiesService.getUserProperties();
  var savedKey = props.getProperty(PROP_LICENSE_KEY);
  var savedStatus = props.getProperty(PROP_LICENSE_STATUS);
  var savedPlan = props.getProperty(PROP_LICENSE_PLAN) || "Free";
  var checkedAt = Number(props.getProperty(PROP_LICENSE_CHECKED_AT) || "0");

  if (!savedKey) {
    return {
      active: false,
      plan: "Free",
      rowLimit: MATCHLEDGER_FREE_ROW_LIMIT,
      cached: false
    };
  }

  var now = Date.now();
  if (savedStatus === "active" && (now - checkedAt) < LICENSE_CACHE_TTL_MS) {
    return {
      active: true,
      plan: savedPlan,
      rowLimit: null,
      cached: true
    };
  }

  // Re-verify silently; on network error, preserve previously active license gracefully
  var recheck = callGumroadVerify(savedKey, false);
  if (recheck.networkError && savedStatus === "active") {
    return {
      active: true,
      plan: savedPlan,
      rowLimit: null,
      cached: true,
      note: "Verified from cache (offline grace mode)"
    };
  }

  if (recheck.valid) {
    props.setProperties({
      MATCHLEDGER_LICENSE_STATUS: "active",
      MATCHLEDGER_LICENSE_PLAN: recheck.plan,
      MATCHLEDGER_LICENSE_CHECKED_AT: String(now)
    });
    return {
      active: true,
      plan: recheck.plan,
      rowLimit: null,
      cached: false
    };
  }

  props.setProperty(PROP_LICENSE_STATUS, "inactive");
  return {
    active: false,
    plan: "Free",
    rowLimit: MATCHLEDGER_FREE_ROW_LIMIT,
    cached: false
  };
}

function verifyLicenseKey(licenseKey) {
  var cleaned = String(licenseKey || "").trim();
  if (!cleaned) {
    return { active: false, plan: "Free", error: "Please enter a valid Gumroad license key." };
  }

  var res = callGumroadVerify(cleaned, true);
  if (res.networkError) {
    return {
      active: false,
      plan: "Free",
      error: "Could not reach license server. Please try again in a moment."
    };
  }

  if (!res.valid) {
    return {
      active: false,
      plan: "Free",
      error: res.message || "License key could not be verified."
    };
  }

  var props = PropertiesService.getUserProperties();
  props.setProperties({
    MATCHLEDGER_LICENSE_KEY: cleaned,
    MATCHLEDGER_LICENSE_STATUS: "active",
    MATCHLEDGER_LICENSE_PLAN: res.plan,
    MATCHLEDGER_LICENSE_CHECKED_AT: String(Date.now())
  });

  return {
    active: true,
    plan: res.plan,
    rowLimit: null,
    message: "MatchLedger " + res.plan + " activated."
  };
}

function clearLicenseKey() {
  var props = PropertiesService.getUserProperties();
  props.deleteProperty(PROP_LICENSE_KEY);
  props.deleteProperty(PROP_LICENSE_STATUS);
  props.deleteProperty(PROP_LICENSE_PLAN);
  props.deleteProperty(PROP_LICENSE_CHECKED_AT);
  return {
    active: false,
    plan: "Free",
    rowLimit: MATCHLEDGER_FREE_ROW_LIMIT
  };
}

function callGumroadVerify(licenseKey, incrementUsesCount) {
  if (!GUMROAD_PRODUCT_ID || GUMROAD_PRODUCT_ID === "REPLACE_WITH_GUMROAD_PRODUCT_ID") {
    return {
      valid: false,
      networkError: false,
      message: "License product ID is not yet configured in this build."
    };
  }

  try {
    var response = UrlFetchApp.fetch("https://api.gumroad.com/v2/licenses/verify", {
      method: "post",
      contentType: "application/x-www-form-urlencoded",
      payload: {
        product_id: GUMROAD_PRODUCT_ID,
        license_key: licenseKey,
        increment_uses_count: incrementUsesCount ? "true" : "false"
      },
      muteHttpExceptions: true
    });

    var code = response.getResponseCode();
    if (code >= 500) {
      return { valid: false, networkError: true };
    }

    var body = JSON.parse(response.getContentText() || "{}");
    if (body.success === true && body.purchase) {
      if (body.purchase.refunded || body.purchase.chargebacked) {
        return { valid: false, networkError: false, message: "This license was refunded or cancelled." };
      }
      if (body.purchase.subscription_ended_at || body.purchase.subscription_failed_at) {
        return { valid: false, networkError: false, message: "This subscription is no longer active." };
      }
      var variant = body.purchase.variants ? String(body.purchase.variants) : "Pro";
      return {
        valid: true,
        networkError: false,
        plan: variant || "Pro"
      };
    }

    return {
      valid: false,
      networkError: false,
      message: body.message || "Invalid license key."
    };
  } catch (err) {
    return { valid: false, networkError: true };
  }
}

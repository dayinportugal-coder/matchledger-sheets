const test = require("node:test");
const assert = require("node:assert/strict");
const engine = require("../src/engine.js");

const STD_MAP = { dateCol: 0, descriptionCol: 1, referenceCol: 2, amountCol: 3 };

test("1. parseAmount handles European/Portuguese currency formats", () => {
  assert.equal(engine.parseAmount("1.234,56"), 1234.56);
  assert.equal(engine.parseAmount("1234,56 €"), 1234.56);
  assert.equal(engine.parseAmount("-2.500,00 EUR"), -2500);
  assert.equal(engine.parseAmount("(450,25 €)"), -450.25);
});

test("2. parseAmount handles US/ISO currency formats and numbers", () => {
  assert.equal(engine.parseAmount("1,234.56"), 1234.56);
  assert.equal(engine.parseAmount("$1,234.56"), 1234.56);
  assert.equal(engine.parseAmount("-$89.90"), -89.9);
  assert.equal(engine.parseAmount(500.126), 500.13);
  assert.equal(engine.parseAmount(""), null);
  assert.equal(engine.parseAmount("N/A"), null);
});

test("3. parseDate handles EU, US, ISO, JS Date objects, and serial numbers", () => {
  assert.equal(engine.formatDateISO(engine.parseDate("15/03/2026")), "2026-03-15");
  assert.equal(engine.formatDateISO(engine.parseDate("15-03-2026")), "2026-03-15");
  assert.equal(engine.formatDateISO(engine.parseDate("2026-03-15")), "2026-03-15");
  assert.equal(engine.formatDateISO(engine.parseDate("03/25/2026")), "2026-03-25");
  assert.equal(engine.formatDateISO(engine.parseDate("03/05/2026", "MDY")), "2026-03-05");
  assert.equal(engine.formatDateISO(engine.parseDate("03/05/2026", "DMY")), "2026-05-03");
  assert.equal(engine.formatDateISO(engine.parseDate(new Date(Date.UTC(2026, 2, 15)))), "2026-03-15");
  // Excel/Sheets serial 46096 = 2026-03-15
  assert.equal(engine.formatDateISO(engine.parseDate(46096)), "2026-03-15");
  assert.equal(engine.parseDate("invalid-date"), null);
});

test("4. detectColumns auto-detects English and Portuguese headers", () => {
  const en = engine.detectColumns(["Posted Date", "Counterparty", "Invoice Ref", "Amount (USD)"]);
  assert.deepEqual(en, { dateCol: 0, descriptionCol: 1, referenceCol: 2, amountCol: 3 });

  const pt = engine.detectColumns(["Data", "Descrição", "Valor", "Fatura"]);
  assert.deepEqual(pt, { dateCol: 0, descriptionCol: 1, amountCol: 2, referenceCol: 3 });
});

test("5. Pass 1: Exact match with reference gives EXACT_REF and high confidence", () => {
  const res = engine.reconcileData({
    bankRows: [["02/03/2026", "SEPA TRF ACME STUDIO", "INV-2026-101", "1.450,00 €"]],
    invoiceRows: [["01/03/2026", "Acme Studio Ltd", "INV-2026-101", "1.450,00 €"]],
    bankMapping: STD_MAP,
    invoiceMapping: STD_MAP
  });
  assert.equal(res.matches.length, 1);
  assert.equal(res.matches[0].matchType, "EXACT_REF");
  assert.ok(res.matches[0].confidence >= 95);
  assert.equal(res.matches[0].feeDiff, 0);
  assert.equal(res.matches[0].dateDiff, 1);
  assert.equal(res.unmatchedBank.length, 0);
  assert.equal(res.unmatchedInvoices.length, 0);
});

test("6. Pass 1: Exact match detects invoice ref embedded inside bank description", () => {
  const res = engine.reconcileData({
    bankRows: [["2026-03-18", "WIRE PAY INV-7789 NORTHWIND", "", "$500.00"]],
    invoiceRows: [["2026-03-01", "Northwind Cloud", "INV-7789", "$500.00"]],
    bankMapping: STD_MAP,
    invoiceMapping: STD_MAP,
    config: { dateWindowDays: 5 }
  });
  assert.equal(res.matches.length, 1);
  assert.equal(res.matches[0].matchType, "EXACT_REF");
});

test("7. Pass 2: Fee-tolerance match captures Stripe/PayPal fees (percentage)", () => {
  const res = engine.reconcileData({
    bankRows: [["04/03/2026", "STRIPE PAYOUT NORTHWIND CLOUD", "NW-8842", "971,00 €"]],
    invoiceRows: [["02/03/2026", "Northwind Cloud BV", "NW-8842", "1.000,00 €"]],
    bankMapping: STD_MAP,
    invoiceMapping: STD_MAP,
    config: { feeTolerancePct: 3.0, feeToleranceFlat: 5.0 }
  });
  assert.equal(res.matches.length, 1);
  assert.equal(res.matches[0].matchType, "FEE_TOLERANCE");
  assert.equal(res.matches[0].feeDiff, -29);
});

test("8. Pass 2: Fee-tolerance match captures flat bank fee", () => {
  const res = engine.reconcileData({
    bankRows: [["05/03/2026", "WIRE ACME STUDIO", "", "196.00"]],
    invoiceRows: [["04/03/2026", "Acme Studio Ltd", "A-12", "200.00"]],
    bankMapping: STD_MAP,
    invoiceMapping: STD_MAP,
    config: { feeTolerancePct: 1.0, feeToleranceFlat: 5.0 }
  });
  assert.equal(res.matches.length, 1);
  assert.equal(res.matches[0].matchType, "FEE_TOLERANCE");
  assert.equal(res.matches[0].feeDiff, -4);
});

test("9. Pass 3: Fuzzy counterparty matching handles noisy bank strings & wider date window", () => {
  const res = engine.reconcileData({
    bankRows: [["20/03/2026", "SEPA DIRECT DEBIT LISBON DESIGN", "", "890,00 €"]],
    invoiceRows: [["05/03/2026", "Lisbon Design Lab Lda", "LDL-512", "890,00 €"]],
    bankMapping: STD_MAP,
    invoiceMapping: STD_MAP,
    config: { dateWindowDays: 5, minFuzzyScore: 60 }
  });
  assert.equal(res.matches.length, 1);
  assert.equal(res.matches[0].matchType, "FUZZY");
  assert.ok(res.matches[0].confidence >= 60);
});

test("10. Saved vendor alias maps cryptic bank descriptor to invoice counterparty", () => {
  const res = engine.reconcileData({
    bankRows: [["18/03/2026", "AMZN MKTP LU 99482", "", "320,50 €"]],
    invoiceRows: [["04/03/2026", "Amazon Web Services", "AWS-03", "320,50 €"]],
    bankMapping: STD_MAP,
    invoiceMapping: STD_MAP,
    aliases: [{ bankPattern: "AMZN MKTP LU", invoiceName: "Amazon Web Services" }],
    config: { dateWindowDays: 5 }
  });
  assert.equal(res.matches.length, 1);
  assert.equal(res.matches[0].matchType, "ALIAS");
  assert.ok(res.matches[0].confidence >= 90);
});

test("11. Pass 4a: Split payment detection (2 bank rows summing to 1 invoice)", () => {
  const res = engine.reconcileData({
    bankRows: [
      ["07/03/2026", "TRF DAVID SANTOS PART 1", "DS-204", "600,00 €"],
      ["09/03/2026", "TRF DAVID SANTOS PART 2", "DS-204", "600,00 €"]
    ],
    invoiceRows: [
      ["05/03/2026", "David Santos Consulting", "DS-204", "1.200,00 €"]
    ],
    bankMapping: STD_MAP,
    invoiceMapping: STD_MAP
  });
  assert.equal(res.matches.length, 1);
  assert.equal(res.matches[0].matchType, "SPLIT_BANK");
  assert.deepEqual(res.matches[0].bankRowNumbers, [2, 3]);
  assert.deepEqual(res.matches[0].invoiceRowNumbers, [2]);
  assert.equal(res.matches[0].bankAmount, 1200);
});

test("12. Pass 4b: Batch payout detection (1 lump bank payout summing to 2 invoices)", () => {
  const res = engine.reconcileData({
    bankRows: [
      ["12/03/2026", "BATCH PAYOUT PORTO LOGISTICS", "", "1.750,00 €"]
    ],
    invoiceRows: [
      ["08/03/2026", "Porto Logistics SA", "PL-101", "1.000,00 €"],
      ["10/03/2026", "Porto Logistics SA", "PL-102", "750,00 €"]
    ],
    bankMapping: STD_MAP,
    invoiceMapping: STD_MAP
  });
  assert.equal(res.matches.length, 1);
  assert.equal(res.matches[0].matchType, "SPLIT_INVOICE");
  assert.deepEqual(res.matches[0].bankRowNumbers, [2]);
  assert.deepEqual(res.matches[0].invoiceRowNumbers, [2, 3]);
});

test("13. Pass 5: Suspect duplicate detector flags same amount + ±1 day + similar description", () => {
  const res = engine.reconcileData({
    bankRows: [
      ["11/03/2026", "SEPA LISBON DESIGN LAB", "", "890,00 €"],
      ["12/03/2026", "SEPA LISBON DESIGN LAB", "", "890,00 €"]
    ],
    invoiceRows: [
      ["10/03/2026", "Lisbon Design Lab", "LDL-1", "890,00 €"]
    ],
    bankMapping: STD_MAP,
    invoiceMapping: STD_MAP
  });
  assert.equal(res.duplicates.length, 1);
  assert.equal(res.duplicates[0].source, "Bank");
  assert.equal(res.duplicates[0].rowA, 2);
  assert.equal(res.duplicates[0].rowB, 3);
  assert.equal(res.summary.suspectDuplicatesCount, 1);
});

test("14. Free tier enforces 50 bank row cap and reports skipped rows", () => {
  const bankRows = [];
  const invRows = [];
  for (let i = 1; i <= 65; i++) {
    bankRows.push(["01/03/2026", "Client " + i, "INV-" + i, String(100 + i)]);
    invRows.push(["01/03/2026", "Client " + i, "INV-" + i, String(100 + i)]);
  }
  const res = engine.reconcileData({
    bankRows,
    invoiceRows: invRows,
    bankMapping: STD_MAP,
    invoiceMapping: STD_MAP,
    config: { isPro: false }
  });
  assert.equal(res.summary.freeTierLimitReached, true);
  assert.equal(res.summary.bankRowsTotal, 65);
  assert.equal(res.summary.bankRowsProcessed, 50);
  assert.equal(res.summary.skippedBankRows, 15);
  assert.equal(res.summary.matchedCount, 50);
});

test("15. Pro tier processes >50 bank rows with no cap", () => {
  const bankRows = [];
  const invRows = [];
  for (let i = 1; i <= 65; i++) {
    bankRows.push(["01/03/2026", "Client " + i, "INV-" + i, String(100 + i)]);
    invRows.push(["01/03/2026", "Client " + i, "INV-" + i, String(100 + i)]);
  }
  const res = engine.reconcileData({
    bankRows,
    invoiceRows: invRows,
    bankMapping: STD_MAP,
    invoiceMapping: STD_MAP,
    config: { isPro: true }
  });
  assert.equal(res.summary.freeTierLimitReached, false);
  assert.equal(res.summary.bankRowsProcessed, 65);
  assert.equal(res.summary.skippedBankRows, 0);
  assert.equal(res.summary.matchedCount, 65);
});

test("16. Empty and malformed rows are safely skipped without crashing", () => {
  const res = engine.reconcileData({
    bankRows: [
      ["", "", "", ""],
      ["not-a-date", "Broken row", "", "abc"],
      ["05/03/2026", "Zero row", "", "0,00 €"],
      ["05/03/2026", "Valid Vendor", "REF-1", "250,00 €"]
    ],
    invoiceRows: [
      [null, null, null, null],
      ["05/03/2026", "Valid Vendor", "REF-1", "250.00"]
    ],
    bankMapping: STD_MAP,
    invoiceMapping: STD_MAP
  });
  assert.equal(res.summary.bankRowsProcessed, 1);
  assert.equal(res.summary.invoiceRowsTotal, 1);
  assert.equal(res.summary.matchedCount, 1);
});

test("17. Unmatched items receive nearest candidate suggestions", () => {
  const res = engine.reconcileData({
    bankRows: [["10/03/2026", "PORTO LOGISTICS PAYMENT", "", "2.000,00 €"]],
    invoiceRows: [["10/03/2026", "Porto Logistics SA", "PL-908", "2.150,00 €"]],
    bankMapping: STD_MAP,
    invoiceMapping: STD_MAP,
    config: { feeTolerancePct: 1, feeToleranceFlat: 5 }
  });
  assert.equal(res.matches.length, 0);
  assert.equal(res.unmatchedBank.length, 1);
  assert.equal(res.unmatchedInvoices.length, 1);
  assert.match(res.unmatchedBank[0].suggestion, /Porto Logistics SA/);
  assert.match(res.unmatchedInvoices[0].suggestion, /PORTO LOGISTICS PAYMENT/);
});

test("18. buildOutputTables generates valid Matched, Unmatched, and Audit sheet arrays", () => {
  const res = engine.reconcileData({
    bankRows: [
      ["02/03/2026", "SEPA ACME STUDIO", "INV-101", "1.450,00 €"],
      ["14/03/2026", "BANK FEE", "FEE-1", "18,50 €"]
    ],
    invoiceRows: [
      ["01/03/2026", "Acme Studio Ltd", "INV-101", "1.450,00 €"],
      ["15/03/2026", "Porto Logistics", "PL-908", "2.150,00 €"]
    ],
    bankMapping: STD_MAP,
    invoiceMapping: STD_MAP
  });

  const tables = engine.buildOutputTables(res, {
    timestampUtc: "2026-03-20T10:00:00.000Z",
    userLabel: "test@example.com",
    bankSheet: "Bank_Statement_Sample",
    invoiceSheet: "Invoices_Sample"
  });

  assert.equal(tables.matchedRows.length, 2); // header + 1 match
  assert.equal(tables.matchedRows[0][0], "Bank Row");
  assert.equal(tables.matchedRows[1][2], "EXACT_REF");

  assert.ok(tables.unmatchedRows.some(r => String(r[0]).includes("UNMATCHED BANK")));
  assert.ok(tables.unmatchedRows.some(r => String(r[0]).includes("UNMATCHED INVOICES")));

  assert.equal(tables.auditHeader.length, 10);
  assert.equal(tables.auditEntry.length, 10);
  assert.equal(tables.auditEntry[0], "2026-03-20T10:00:00.000Z");
  assert.equal(tables.auditEntry[5], 1); // matchedCount
  assert.equal(tables.auditEntry[8], 1450); // totalReconciledValue
});

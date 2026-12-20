import fs from "node:fs";
import path from "node:path";
import { execFileSync } from "node:child_process";

const ROOT = "/workspace/matchledger-sheets";
const OUT_DIR = path.join(ROOT, "marketplace/assets");
const TMP_DIR = path.join(ROOT, "marketplace/.tmp-html");
fs.mkdirSync(OUT_DIR, { recursive: true });
fs.mkdirSync(TMP_DIR, { recursive: true });

const sidebarRaw = fs.readFileSync(path.join(ROOT, "src/Sidebar.html"), "utf8");

function buildSidebarWithMock(mode) {
  const mockScript = `
  <script>
    window.google = {
      script: {
        run: (function() {
          function makeRunner(ok, err) {
            return {
              withSuccessHandler: function(fn) { return makeRunner(fn, err); },
              withFailureHandler: function(fn) { return makeRunner(ok, fn); },
              getSpreadsheetContext: function() {
                setTimeout(function() {
                  ok && ok({
                    spreadsheetName: "Q1 2026 Bank Reconciliation — Acme Studio",
                    freeRowLimit: 50,
                    upgradeUrl: "https://netmend.gumroad.com/l/matchledger-pro",
                    license: { active: false, plan: "Free", rowLimit: 50 },
                    aliases: [
                      { bankPattern: "AMZN MKTP LU", invoiceName: "Amazon Web Services" },
                      { bankPattern: "STRIPE PAYOUT NW", invoiceName: "Northwind Cloud BV" },
                      { bankPattern: "SEPA LDL PORTO", invoiceName: "Lisbon Design Lab Lda" }
                    ],
                    sheets: [
                      {
                        name: "Bank_Statement_Sample",
                        rowCount: 8,
                        headers: ["Date", "Description", "Reference", "Amount (EUR)"],
                        detected: { dateCol: 0, descriptionCol: 1, referenceCol: 2, amountCol: 3 }
                      },
                      {
                        name: "Invoices_Sample",
                        rowCount: 6,
                        headers: ["Issue Date", "Counterparty", "Invoice Number", "Total Amount"],
                        detected: { dateCol: 0, descriptionCol: 1, referenceCol: 2, amountCol: 3 }
                      }
                    ]
                  });
                }, 10);
              },
              navigateToSheet: function() {},
              runReconciliation: function() {}
            };
          }
          return makeRunner(null, null);
        })()
      }
    };
  </script>`;

  let postInit = "";
  if (mode === "reconcile") {
    postInit = `
    <script>
      window.addEventListener("load", function() {
        setTimeout(function() {
          var det = document.querySelector("details");
          if (det) det.removeAttribute("open");
        }, 60);
      });
    </script>`;
  } else if (mode === "results") {
    postInit = `
    <script>
      window.addEventListener("load", function() {
        setTimeout(function() {
          // Collapse Matching Rules so Last Run Summary is fully visible above the fold in 800px height
          var det = document.querySelector("details");
          if (det) det.removeAttribute("open");
          document.getElementById("resultsCard").style.display = "flex";
          document.getElementById("resMatched").textContent = "5";
          document.getElementById("resUnmatched").textContent = "3";
          document.getElementById("reconciledValChip").textContent = "€4,860.50";
          var dupe = document.getElementById("resDupeNote");
          dupe.style.display = "block";
          dupe.textContent = "⚠ 1 suspect duplicate pair flagged in Unmatched tab.";
          window.scrollTo(0, 460);
        }, 60);
      });
    </script>`;
  } else if (mode === "rules") {
    postInit = `
    <script>
      window.addEventListener("load", function() {
        setTimeout(function() {
          document.querySelector('[data-tab="rules"]').click();
        }, 60);
      });
    </script>`;
  }

  return sidebarRaw
    .replace("<head>", "<head>" + mockScript)
    .replace("</body>", postInit + "</body>");
}

function buildSheetsShell({ docTitle, activeTab, tabs, formulaText, activeCell, colWidths, headers, rows, headerStyle, sidebarFile }) {
  const colLetters = headers.map((_, idx) => String.fromCharCode(65 + idx));
  const totalCols = Math.max(headers.length + 2, 10);
  while (colLetters.length < totalCols) {
    colLetters.push(String.fromCharCode(65 + colLetters.length));
  }

  const colgroup = `<col style="width:42px;">` + colLetters.map((_, i) => `<col style="width:${colWidths[i] || 95}px;">`).join("");

  const thead = `<tr><th class="corner"></th>` + colLetters.map(l => `<th class="col-hdr">${l}</th>`).join("") + `</tr>`;

  const allRows = [];
  // Row 1 = sheet header row
  allRows.push(`<tr class="sheet-hdr-row" style="background:${headerStyle.bg};color:${headerStyle.fg};"><td class="row-hdr">1</td>` +
    colLetters.map((_, i) => `<td class="cell hdr-cell">${headers[i] || ""}</td>`).join("") + `</tr>`);

  // Data rows
  rows.forEach((r, rIdx) => {
    const isSection = typeof r[0] === "string" && r[0].startsWith("---");
    if (isSection) {
      allRows.push(`<tr class="section-row"><td class="row-hdr">${rIdx + 2}</td><td class="cell" colspan="${colLetters.length}">${r[0]}</td></tr>`);
      return;
    }
    const rowClass = "";
    allRows.push(`<tr class="${rowClass}"><td class="row-hdr">${rIdx + 2}</td>` +
      colLetters.map((_, cIdx) => {
        const val = r[cIdx] !== undefined ? r[cIdx] : "";
        const isNum = typeof val === "string" && (/^[\-€$]?[0-9.,]+(\s*€|%)?$/.test(val.trim()));
        const isBadge = cIdx === 2 && /^(EXACT_REF|EXACT|FEE_TOLERANCE|ALIAS|SPLIT_BANK)$/.test(String(val));
        const isActive = (rIdx === 0 && cIdx === 0);
        let cellHtml = String(val);
        if (isBadge) {
          const cls = val.startsWith("EXACT") ? "tag-green" : (val === "FEE_TOLERANCE" ? "tag-amber" : "tag-blue");
          cellHtml = `<span class="tag ${cls}">${val}</span>`;
        }
        return `<td class="cell ${isNum ? "num" : ""} ${isActive ? "active-cell" : ""}">${cellHtml}</td>`;
      }).join("") + `</tr>`);
  });

  // Fill remaining rows up to 24 so grid fills viewport naturally
  for (let r = rows.length + 2; r <= 24; r++) {
    allRows.push(`<tr><td class="row-hdr">${r}</td>` + colLetters.map(() => `<td class="cell"></td>`).join("") + `</tr>`);
  }

  const tabsHtml = tabs.map(t =>
    `<div class="sheet-tab ${t === activeTab ? "active" : ""}">${t}</div>`
  ).join("");

  return `<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<style>
  * { box-sizing: border-box; margin: 0; padding: 0; }
  html, body {
    width: 1280px;
    height: 800px;
    overflow: hidden;
    font-family: "Roboto", -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
    background: #f9fbfd;
    color: #202124;
    font-size: 13px;
  }
  .app {
    display: flex;
    flex-direction: column;
    width: 1280px;
    height: 800px;
  }
  /* Google Sheets Top Header */
  .top-bar {
    height: 56px;
    background: #f9fbfd;
    padding: 6px 14px 4px;
    display: flex;
    align-items: center;
    justify-content: space-between;
  }
  .top-left {
    display: flex;
    align-items: center;
    gap: 10px;
  }
  .sheets-icon {
    width: 34px;
    height: 34px;
    border-radius: 6px;
    background: #0f9d58;
    display: flex;
    align-items: center;
    justify-content: center;
    color: #fff;
    font-weight: 700;
    font-size: 18px;
  }
  .doc-meta {
    display: flex;
    flex-direction: column;
    gap: 2px;
  }
  .doc-title {
    font-size: 16px;
    font-weight: 400;
    color: #202124;
    line-height: 1.2;
  }
  .menu-bar {
    display: flex;
    gap: 12px;
    font-size: 13px;
    color: #202124;
  }
  .menu-bar span.hl {
    background: #e8f0fe;
    color: #1967d2;
    padding: 0 5px;
    border-radius: 3px;
    font-weight: 500;
  }
  .top-right {
    display: flex;
    align-items: center;
    gap: 12px;
  }
  .share-btn {
    background: #c2e7ff;
    color: #001d35;
    font-weight: 500;
    font-size: 13px;
    padding: 8px 18px;
    border-radius: 20px;
  }
  .avatar {
    width: 30px;
    height: 30px;
    border-radius: 50%;
    background: #1a73e8;
    color: #fff;
    font-size: 13px;
    font-weight: 500;
    display: flex;
    align-items: center;
    justify-content: center;
  }
  /* Toolbar pill */
  .toolbar {
    height: 36px;
    margin: 0 12px 6px;
    padding: 0 14px;
    background: #edf2fa;
    border-radius: 20px;
    display: flex;
    align-items: center;
    gap: 14px;
    font-size: 12px;
    color: #444746;
  }
  .tb-sep {
    width: 1px;
    height: 16px;
    background: #c7c7c7;
  }
  /* Formula bar */
  .formula-bar {
    height: 28px;
    background: #ffffff;
    border-top: 1px solid #e0e0e0;
    border-bottom: 1px solid #e0e0e0;
    display: flex;
    align-items: center;
    font-size: 12px;
  }
  .name-box {
    width: 90px;
    padding: 0 10px;
    border-right: 1px solid #e0e0e0;
    color: #202124;
  }
  .fx {
    padding: 0 10px;
    color: #5f6368;
    font-style: italic;
    font-weight: 600;
  }
  .formula-val {
    color: #202124;
  }
  /* Main workspace: grid + 300px sidebar */
  .workspace {
    flex: 1;
    display: flex;
    min-height: 0;
    background: #ffffff;
  }
  .grid-pane {
    flex: 1;
    display: flex;
    flex-direction: column;
    min-width: 0;
    overflow: hidden;
  }
  .grid-scroll {
    flex: 1;
    overflow: hidden;
  }
  table.grid {
    border-collapse: collapse;
    table-layout: fixed;
    width: 100%;
    font-size: 12px;
  }
  th.corner, th.col-hdr, td.row-hdr {
    background: #f8f9fa;
    border: 1px solid #e0e0e0;
    color: #5f6368;
    font-weight: 500;
    font-size: 11px;
    text-align: center;
    height: 24px;
  }
  td.cell {
    border: 1px solid #e2e3e3;
    padding: 3px 7px;
    height: 25px;
    white-space: nowrap;
    overflow: hidden;
    text-overflow: ellipsis;
    color: #202124;
  }
  td.hdr-cell {
    font-weight: 600;
    font-size: 12px;
  }
  td.num {
    text-align: right;
    font-variant-numeric: tabular-nums;
  }
  td.active-cell {
    outline: 2px solid #1a73e8;
    outline-offset: -1px;
  }
  tr.section-row td.cell {
    background: #f8f9fa;
    font-weight: 600;
    color: #3c4043;
    font-size: 11px;
  }
  .tag {
    display: inline-block;
    padding: 1px 6px;
    border-radius: 10px;
    font-size: 10px;
    font-weight: 600;
  }
  .tag-green { background: #e6f4ea; color: #137333; }
  .tag-amber { background: #fef7e0; color: #b06000; }
  .tag-blue  { background: #e8f0fe; color: #1967d2; }

  /* Bottom sheet tabs */
  .sheet-tabs {
    height: 36px;
    background: #f9fbfd;
    border-top: 1px solid #dadce0;
    display: flex;
    align-items: center;
    padding: 0 12px;
    gap: 4px;
  }
  .sheet-tab {
    padding: 6px 12px;
    font-size: 12px;
    color: #444746;
    border-radius: 4px 4px 0 0;
  }
  .sheet-tab.active {
    background: #e1e9f7;
    color: #0b57d0;
    font-weight: 500;
  }

  /* Native 300px Google Sheets Add-on Sidebar */
  .sidebar-host {
    width: 300px;
    flex-shrink: 0;
    border-left: 1px solid #dadce0;
    background: #ffffff;
    display: flex;
    flex-direction: column;
  }
  .sidebar-chrome {
    height: 44px;
    padding: 0 12px;
    border-bottom: 1px solid #dadce0;
    display: flex;
    align-items: center;
    justify-content: space-between;
    background: #ffffff;
  }
  .sidebar-title-wrap {
    display: flex;
    align-items: center;
    gap: 8px;
  }
  .sidebar-logo {
    width: 20px;
    height: 20px;
    border-radius: 4px;
    background: #1a73e8;
    color: #fff;
    font-size: 11px;
    font-weight: 700;
    display: flex;
    align-items: center;
    justify-content: center;
  }
  .sidebar-title {
    font-size: 14px;
    font-weight: 500;
    color: #202124;
  }
  .sidebar-close {
    color: #5f6368;
    font-size: 16px;
  }
  .sidebar-frame {
    flex: 1;
    width: 100%;
    border: none;
  }
</style>
</head>
<body>
  <div class="app">
    <div class="top-bar">
      <div class="top-left">
        <div class="sheets-icon">⊞</div>
        <div class="doc-meta">
          <div class="doc-title">${docTitle}</div>
          <div class="menu-bar">
            <span>File</span><span>Edit</span><span>View</span><span>Insert</span><span>Format</span><span>Data</span><span>Tools</span><span class="hl">Extensions</span><span>Help</span>
          </div>
        </div>
      </div>
      <div class="top-right">
        <div class="share-btn">Share</div>
        <div class="avatar">DS</div>
      </div>
    </div>

    <div class="toolbar">
      <span>↶</span><span>↷</span><span>🖨</span><span class="tb-sep"></span>
      <span>100%</span><span class="tb-sep"></span>
      <span>€</span><span>%</span><span>.00</span><span class="tb-sep"></span>
      <span>Roboto</span><span>10</span><span class="tb-sep"></span>
      <strong>B</strong><em>I</em><span>⊞</span><span>≡</span><span>Filter</span>
    </div>

    <div class="formula-bar">
      <div class="name-box">${activeCell}</div>
      <div class="fx">fx</div>
      <div class="formula-val">${formulaText}</div>
    </div>

    <div class="workspace">
      <div class="grid-pane">
        <div class="grid-scroll">
          <table class="grid">
            <colgroup>${colgroup}</colgroup>
            <thead>${thead}</thead>
            <tbody>${allRows.join("")}</tbody>
          </table>
        </div>
        <div class="sheet-tabs">
          <span style="margin-right:8px;color:#5f6368;">+</span>
          ${tabsHtml}
        </div>
      </div>
      <aside class="sidebar-host">
        <div class="sidebar-chrome">
          <div class="sidebar-title-wrap">
            <div class="sidebar-logo">M</div>
            <div class="sidebar-title">MatchLedger</div>
          </div>
          <div class="sidebar-close">✕</div>
        </div>
        <iframe class="sidebar-frame" src="${sidebarFile}"></iframe>
      </aside>
    </div>
  </div>
</body>
</html>`;
}

const scenarios = [
  {
    name: "screenshot-1-reconcile",
    mode: "reconcile",
    docTitle: "Q1 2026 Bank Reconciliation — Acme Studio",
    activeTab: "Bank_Statement_Sample",
    tabs: ["Bank_Statement_Sample", "Invoices_Sample"],
    activeCell: "A2",
    formulaText: "02/03/2026",
    colWidths: [98, 285, 130, 120, 95, 95, 95],
    headerStyle: { bg: "#f1f3f4", fg: "#202124" },
    headers: ["Date", "Description", "Reference", "Amount (EUR)"],
    rows: [
      ["02/03/2026", "SEPA TRF ACME STUDIO LTD", "INV-2026-101", "1.450,00 €"],
      ["04/03/2026", "STRIPE PAYOUT NORTHWIND CLOUD", "NW-8842", "971,00 €"],
      ["05/03/2026", "AMZN MKTP LU AWS SERVICES", "AWS-MAR", "320,50 €"],
      ["07/03/2026", "TRF DAVID SANTOS CONSULTING PART 1", "DS-204", "600,00 €"],
      ["09/03/2026", "TRF DAVID SANTOS CONSULTING PART 2", "DS-204", "600,00 €"],
      ["11/03/2026", "SEPA LISBON DESIGN LAB", "", "890,00 €"],
      ["11/03/2026", "SEPA LISBON DESIGN LAB", "", "890,00 €"],
      ["14/03/2026", "BANK FEE MONTHLY ACCOUNT", "FEE-03", "18,50 €"]
    ]
  },
  {
    name: "screenshot-2-results-audit",
    mode: "results",
    docTitle: "Q1 2026 Bank Reconciliation — Acme Studio",
    activeTab: "MatchLedger_Matched",
    tabs: ["Bank_Statement_Sample", "Invoices_Sample", "MatchLedger_Matched", "MatchLedger_Unmatched", "MatchLedger_Audit"],
    activeCell: "A2",
    formulaText: "Row 2",
    colWidths: [64, 60, 108, 54, 72, 72, 60, 48, 148, 184],
    headerStyle: { bg: "#e8f0fe", fg: "#1967d2" },
    headers: ["Bank Row", "Inv Row", "Match Type", "Conf %", "Bank Amt", "Inv Amt", "Fee/Diff", "Δ Days", "Counterparty", "Notes"],
    rows: [
      ["Row 2", "Row 2", "EXACT_REF", "100%", "1,450.00", "1,450.00", "0.00", "1", "Acme Studio Ltd", "Exact amount & invoice ref"],
      ["Row 3", "Row 3", "FEE_TOLERANCE", "94%", "971.00", "1,000.00", "-29.00", "2", "Northwind Cloud BV", "Fee diff -29.00 (2.9%)"],
      ["Row 4", "Row 4", "ALIAS", "98%", "320.50", "320.50", "0.00", "1", "Amazon Web Services", "Matched via vendor alias"],
      ["Row 5, 6", "Row 5", "SPLIT_BANK", "82%", "1,200.00", "1,200.00", "0.00", "", "David Santos Consulting", "2 bank rows sum to 1 inv"],
      ["Row 7", "Row 6", "EXACT", "96%", "890.00", "890.00", "0.00", "1", "Lisbon Design Lab Lda", "Exact amount within ±5d"]
    ]
  },
  {
    name: "screenshot-3-rules-license",
    mode: "rules",
    docTitle: "Q1 2026 Bank Reconciliation — Acme Studio",
    activeTab: "MatchLedger_Unmatched",
    tabs: ["Bank_Statement_Sample", "Invoices_Sample", "MatchLedger_Matched", "MatchLedger_Unmatched", "MatchLedger_Audit"],
    activeCell: "A3",
    formulaText: "Bank",
    colWidths: [112, 76, 82, 188, 76, 72, 310],
    headerStyle: { bg: "#fef7e0", fg: "#b06000" },
    headers: ["SECTION", "Row", "Date", "Description / Counterparty", "Amount", "Reference", "Nearest Candidate"],
    rows: [
      ["--- UNMATCHED BANK TRANSACTIONS (2) ---", "", "", "", "", "", ""],
      ["Bank", "Row 8", "2026-03-11", "SEPA LISBON DESIGN LAB", "890.00", "", "Row 7 (Porto Logistics SA, diff 1260.00)"],
      ["Bank", "Row 9", "2026-03-14", "BANK FEE MONTHLY ACCOUNT", "18.50", "FEE-03", "Row 7 (Porto Logistics SA, diff 2131.50)"],
      ["", "", "", "", "", "", ""],
      ["--- UNMATCHED INVOICES (1) ---", "", "", "", "", "", ""],
      ["Invoice", "Row 7", "2026-03-15", "Porto Logistics SA", "2,150.00", "PL-908", "Row 8 (SEPA LISBON DESIGN LAB, diff 1260.00)"],
      ["", "", "", "", "", "", ""],
      ["--- SUSPECT DUPLICATES (1) ---", "", "", "", "", "", ""],
      ["Duplicate (Bank)", "Row 7 & 8", "2026-03-11", "SEPA LISBON DESIGN LAB", "890.00", "", "Similarity 100%"]
    ]
  }
];

for (const sc of scenarios) {
  const sbFile = path.join(TMP_DIR, sc.name + "-sidebar.html");
  const pageFile = path.join(TMP_DIR, sc.name + ".html");
  const outPng = path.join(OUT_DIR, sc.name + ".png");

  fs.writeFileSync(sbFile, buildSidebarWithMock(sc.mode));
  fs.writeFileSync(pageFile, buildSheetsShell({ ...sc, sidebarFile: sc.name + "-sidebar.html" }));

  execFileSync("/usr/bin/google-chrome", [
    "--headless=new",
    "--disable-gpu",
    "--no-sandbox",
    "--hide-scrollbars",
    "--window-size=1280,800",
    "--virtual-time-budget=2000",
    "--screenshot=" + outPng,
    "file://" + pageFile
  ], { stdio: "pipe" });

  console.log("Rendered", outPng);
}

fs.rmSync(TMP_DIR, { recursive: true, force: true });

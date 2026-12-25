const SPREADSHEET_ID = "1o-JsIh3L0bxdk4AEsaVR-yh70WmpRn6ktGGRSAKOneQ";
const NTFY_TOPIC = "rr-cashbook-live-2026"; // R&R Cashbook instant push alerts via ntfy.sh

function doGet(e) {
  const action = e && e.parameter && e.parameter.action;
  if (!action) {
    // Serve mobile app directly over Google HTTPS when opened on any phone!
    return HtmlService.createHtmlOutputFromFile("Index")
      .setTitle("Ruchi & Rajeev — Cashbook FY 26-27")
      .addMetaTag("viewport", "width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no");
  }

  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  if (action === "summary") {
    const earn = ss.getSheetByName("Earnings (FY 26-27)");
    const exp = ss.getSheetByName("Expenses & Outflows (FY 26-27)");
    const conf = ss.getSheetByName("Needs Confirmation");
    const ld = ss.getSheetByName("Personal Len-Den");
    const sav = ss.getSheetByName("Savings & Investments");

    const earnLast = Math.max(6, earn.getLastRow());
    const earnRows = earn.getRange(6, 1, Math.max(1, Math.min(40, earnLast - 5)), 8).getValues()
      .map((r, i) => ({ rowNumber: 6 + i, cols: r })).reverse();

    const expLast = Math.max(5, exp.getLastRow());
    const expAll = exp.getRange(1, 1, expLast, 6).getValues();
    const expSummaryRows = exp.getRange(5, 1, Math.max(1, expLast - 4), 6).getValues();

    let trueExpenses = null;
    let ccSettlements = null;
    let assetTransfers = null;
    let sumTrue = 0, sumCC = 0, sumAsset = 0;
    let currentSection = "";

    for (let i = 0; i < expAll.length; i++) {
      const colA = String(expAll[i][0] || "").trim();
      const colB = String(expAll[i][1] || "").trim();
      const label = (colA + " " + colB).trim();
      const valF = Number(expAll[i][5]) || 0;
      if (!label) continue;

      if (/section\s*a|true\s*(business\s*&\s*personal\s*)?expenses/i.test(label) && valF === 0) {
        currentSection = "A"; continue;
      }
      if (/section\s*b|credit\s*card\s*(bill\s*)?settlements/i.test(label) && valF === 0) {
        currentSection = "B"; continue;
      }
      if (/section\s*c|asset\s*(&|and)?\s*investment\s*transfers|asset\s*transfers/i.test(label) && valF === 0) {
        currentSection = "C"; continue;
      }
      if (/section\s*d|len-den\s*&?\s*team\s*pass-through/i.test(label) && valF === 0) {
        currentSection = "D"; continue;
      }

      if (/^(total|subtotal)/i.test(colA) || /^(total|subtotal)/i.test(colB) || /section\s*[abcd]\s*total/i.test(label)) {
        if (/true\s*exp|section\s*a/i.test(label) && valF > 0) { trueExpenses = valF; continue; }
        if (/credit\s*card|cc\s*settlement|section\s*b/i.test(label) && valF > 0) { ccSettlements = valF; continue; }
        if (/asset\s*transfer|investment|section\s*c/i.test(label) && valF > 0) { assetTransfers = valF; continue; }
        continue;
      }

      if (/^(category|all categories|grand total|total outflows|particulars)/i.test(colA) || /^(all categories|grand total)/i.test(colB)) continue;

      if (i >= 4 && valF > 0) {
        if (currentSection === "A") sumTrue += valF;
        else if (currentSection === "B") sumCC += valF;
        else if (currentSection === "C") sumAsset += valF;
        else if (currentSection === "D") { /* Len-Den pass-through excluded from expenses & assets */ }
        else {
          if (/credit\s*card|cc\s*bill|cc\s*repayment|cred\b/i.test(label)) sumCC += valF;
          else if (/investment|asset\s*transfer|suryoday|fd\b|ppf|mutual\s*fund|\bmf\b/i.test(label)) sumAsset += valF;
          else if (!/family\s*\/\s*friends|settlements\s*&\s*team|len-den|loan\s*emi/i.test(label)) sumTrue += valF;
        }
      }
    }

    const totalIncome = Number(earn.getRange("C3").getValue()) || 0;
    const f3Val = Number(exp.getRange("F3").getValue()) || 0;
    const finalTrueExpenses = trueExpenses !== null ? trueExpenses : (sumTrue > 0 ? sumTrue : f3Val);
    const finalCC = ccSettlements !== null ? ccSettlements : sumCC;
    const finalAsset = assetTransfers !== null ? assetTransfers : sumAsset;
    const netSurplus = totalIncome - finalTrueExpenses;

    const confLast = Math.max(5, conf.getLastRow());
    const confRows = conf.getRange(5, 1, Math.max(1, Math.min(60, confLast - 4)), 9).getValues()
      .map((r, i) => ({ rowNumber: 5 + i, cols: r }));

    const ldLast = Math.max(20, ld.getLastRow());
    const ldLedger = ld.getRange(20, 1, Math.max(1, Math.min(30, ldLast - 19)), 10).getValues()
      .map((r, i) => ({ rowNumber: 20 + i, cols: r })).reverse();

    return jsonOut({
      ok: true,
      updatedAt: new Date().toISOString(),
      kpis: {
        rajeevIncome: earn.getRange("E3").getValue(),
        ruchiIncome: earn.getRange("G3").getValue(),
        totalIncome: totalIncome,
        deccanTotal: earn.getRange("I3").getValue(),
        outlierTotal: earn.getRange("C4").getValue(),
        scalerTotal: earn.getRange("E4").getValue(),
        totalOutflows: finalTrueExpenses,
        totalExpenses: finalTrueExpenses,
        ccSettlements: finalCC,
        assetTransfers: finalAsset,
        netSurplus: netSurplus,
        liquidSavings: sav.getRange("D6").getValue(),
        activeFDs: sav.getRange("D7").getValue(),
        ppfTotal: sav.getRange("D8").getValue(),
        mfTotal: sav.getRange("D9").getValue(),
        pendingConfirmations: conf.getRange("E3").getValue()
      },
      recentEarnings: earnRows.map(x => x.cols),
      earningsWithRows: earnRows,
      expensesSummary: expSummaryRows,
      confirmations: confRows.map(x => x.cols),
      confirmationsWithRows: confRows,
      lenDenSummary: ld.getRange(6, 1, 11, 6).getValues().map((r, i) => ({ rowNumber: 6 + i, cols: r })),
      lenDenWithRows: ldLedger,
      savingsAccounts: sav.getRange(14, 1, 5, 6).getValues(),
      activeFDsList: sav.getRange(22, 1, 10, 6).getValues()
    });
  }
  return jsonOut({ ok: false, error: "Unknown action" });
}

function doPost(e) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const body = JSON.parse(e.postData.contents);
  const action = body.action;

  if (action === "addEarning") {
    const sh = ss.getSheetByName("Earnings (FY 26-27)");
    const dt = body.date;
    sh.appendRow([dt, dt.slice(0, 7), body.person, body.client, Number(body.amount), body.bank, body.itrHead || "Business / Profession (44ADA)", body.remarks || "Mobile App Entry", "Mobile App"]);
    return jsonOut({ ok: true });
  }

  if (action === "editEarning") {
    const sh = ss.getSheetByName("Earnings (FY 26-27)");
    const r = Number(body.rowNumber);
    if (body.date) { sh.getRange(r, 1).setValue(body.date); sh.getRange(r, 2).setValue(body.date.slice(0, 7)); }
    if (body.person) sh.getRange(r, 3).setValue(body.person);
    if (body.client) sh.getRange(r, 4).setValue(body.client);
    if (body.amount !== undefined && body.amount !== "") sh.getRange(r, 5).setValue(Number(body.amount));
    if (body.bank) sh.getRange(r, 6).setValue(body.bank);
    if (body.remarks !== undefined) sh.getRange(r, 8).setValue(body.remarks);
    return jsonOut({ ok: true });
  }

  if (action === "addLenDen") {
    const sh = ss.getSheetByName("Personal Len-Den");
    const amt = Number(body.amount);
    sh.appendRow([body.date, body.person, body.bank, body.counterparty, body.type === "Received" ? "Received (In)" : "Given (Out)", body.type === "Received" ? amt : 0, body.type === "Given" ? amt : 0, body.remarks || "Mobile App Entry", "Due / Settlement", body.remarks || ""]);
    return jsonOut({ ok: true });
  }

  if (action === "editLenDen") {
    const sh = ss.getSheetByName("Personal Len-Den");
    const r = Number(body.rowNumber);
    const amt = Number(body.amount);
    if (body.date) sh.getRange(r, 1).setValue(body.date);
    if (body.person) sh.getRange(r, 2).setValue(body.person);
    if (body.bank) sh.getRange(r, 3).setValue(body.bank);
    if (body.counterparty) sh.getRange(r, 4).setValue(body.counterparty);
    if (body.type) {
      sh.getRange(r, 5).setValue(body.type === "Received" ? "Received (In)" : "Given (Out)");
      sh.getRange(r, 6).setValue(body.type === "Received" ? amt : 0);
      sh.getRange(r, 7).setValue(body.type === "Given" ? amt : 0);
    }
    if (body.remarks !== undefined) sh.getRange(r, 10).setValue(body.remarks);
    return jsonOut({ ok: true });
  }

  if (action === "settlePerson") {
    const sh = ss.getSheetByName("Personal Len-Den");
    const r = Number(body.rowNumber);
    const ledgerNet = Number(sh.getRange(r, 2).getValue() || 0) - Number(sh.getRange(r, 3).getValue() || 0);
    const desiredFinal = Number(body.finalBalance || 0);
    const adj = desiredFinal - ledgerNet;
    sh.getRange(r, 5).setValue(adj);
    sh.getRange(r, 6).setFormula("=B" + r + "-C" + r + "+E" + r);
    if (body.remarks !== undefined) sh.getRange(r, 7).setValue(body.remarks);
    return jsonOut({ ok: true, adjustment: adj, finalBalance: desiredFinal });
  }

  if (action === "resolveConfirmation") {
    const sh = ss.getSheetByName("Needs Confirmation");
    const r = Number(body.rowNumber);
    if (body.date) sh.getRange(r, 1).setValue(body.date);
    if (body.person) sh.getRange(r, 2).setValue(body.person);
    if (body.amount !== undefined && body.amount !== "") sh.getRange(r, 5).setValue(Number(body.amount));
    if (body.category) sh.getRange(r, 6).setValue(body.category);
    if (body.remarks !== undefined) sh.getRange(r, 8).setValue(body.remarks);
    sh.getRange(r, 9).setValue(body.resolution);
    return jsonOut({ ok: true });
  }

  if (action === "ingestWebhook") {
    return ingestText(ss, body.person || "Rajeev", body.source || "Mobile SMS/App", String(body.text || ""));
  }

  return jsonOut({ ok: false, error: "Unknown action" });
}

// 15-Minute Gmail Auto-Sync Trigger (Set in Apps Script -> Triggers)
function syncGmailEvery15Min() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const threads = GmailApp.search('newer_than:1d (CBSSBI OR "HDFC Bank" OR Wise OR PayPal OR "LIC of India" OR CRED OR Suryoday OR Deccan OR Outlier OR Scaler)', 0, 20);
  threads.forEach(th => {
    const msg = th.getMessages().pop();
    const txt = msg.getSubject() + " " + msg.getPlainBody().slice(0, 400);
    ingestText(ss, "Auto-Gmail", "Gmail Alert", txt);
  });
}

function setupCloudTriggers() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === "syncGmailEvery15Min") ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger("syncGmailEvery15Min").timeBased().everyMinutes(15).create();
  ScriptApp.newTrigger("syncGmailEvery15Min").timeBased().atHour(23).everyDays(1).inTimezone("Asia/Kolkata").create();
}

function ingestText(ss, person, source, text) {
  const amtMatch = text.match(/(?:INR|Rs\.?|₹)\s*([\d,]+(?:\.\d{1,2})?)/i);
  const amt = amtMatch ? Number(amtMatch[1].replace(/,/g, "")) : 0;
  if (!amt) return jsonOut({ ok: true, skipped: "No amount" });

  const isCredit = /credited|received|deposited|refund|you got paid/i.test(text) && !/debited|spent|paid to/i.test(text);
  const typeLabel = isCredit ? "Credit (In)" : "Debit (Out)";
  const today = Utilities.formatDate(new Date(), "Asia/Kolkata", "yyyy-MM-dd");

  const sh = ss.getSheetByName("Needs Confirmation");
  const lastRow = sh.getLastRow();
  if (lastRow >= 5) {
    const recent = sh.getRange(Math.max(5, lastRow - 19), 1, Math.min(20, lastRow - 4), 7).getValues();
    if (recent.some(r => String(r[0]).slice(0,10) === today && Number(r[4]) === amt && String(r[6]).slice(0,25) === text.slice(0,25))) {
      return jsonOut({ ok: true, skipped: "Duplicate" });
    }
  }
  sh.appendRow([today, person, source, typeLabel, amt, "Auto-Captured (" + source + ")", text.slice(0, 120), "Confirm Category & Remarks", ""]);

  if (NTFY_TOPIC) {
    try {
      UrlFetchApp.fetch("https://ntfy.sh/" + NTFY_TOPIC, {
        method: "post",
        payload: person + ": " + typeLabel + " ₹" + amt + " (" + source + "). Open Ruchi & Rajeev App -> Confirm.",
        headers: { "Title": "New Transaction: ₹" + amt, "Priority": "high" }
      });
    } catch (err) {}
  }
  return jsonOut({ ok: true, captured: amt, type: typeLabel });
}

function jsonOut(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

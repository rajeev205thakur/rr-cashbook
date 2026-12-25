const SPREADSHEET_ID = "1o-JsIh3L0bxdk4AEsaVR-yh70WmpRn6ktGGRSAKOneQ";

function doGet(e) {
  const action = e && e.parameter && e.parameter.action;
  if (!action) {
    return HtmlService.createHtmlOutputFromFile("Index")
      .setTitle("R&R Cashbook — Portfolio & Daily Ledger")
      .addMetaTag("viewport", "width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no");
  }

  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  if (action === "summary") {
    const earn = ss.getSheetByName("Earnings (FY 26-27)");
    const exp = ss.getSheetByName("Expenses & Outflows (FY 26-27)");
    const conf = ss.getSheetByName("Needs Confirmation");
    const ld = ss.getSheetByName("Personal Len-Den");
    const sav = ss.getSheetByName("Savings & Investments");
    const ccSheet = ss.getSheetByName("Credit Cards & EMIs");

    const earnLast = Math.max(6, earn.getLastRow());
    const earnRows = earn.getRange(6, 1, Math.max(1, Math.min(40, earnLast - 5)), 8).getValues()
      .map((r, i) => ({ rowNumber: 6 + i, cols: r })).reverse();

    const expLast = Math.max(5, exp.getLastRow());
    const expAll = exp.getRange(1, 1, expLast, 6).getValues();
    const expSummaryRows = exp.getRange(5, 1, Math.max(1, expLast - 4), 6).getValues();

    let trueExpenses = null, ccSettlements = null, assetTransfers = null;
    let sumTrue = 0, sumCC = 0, sumAsset = 0, currentSection = "";

    for (let i = 0; i < expAll.length; i++) {
      const colA = String(expAll[i][0] || "").trim();
      const colB = String(expAll[i][1] || "").trim();
      const label = (colA + " " + colB).trim();
      const valF = Number(expAll[i][5]) || 0;
      if (!label) continue;
      if (/section\s*a|true\s*(business\s*&\s*personal\s*)?expenses/i.test(label) && valF === 0) { currentSection = "A"; continue; }
      if (/section\s*b|credit\s*card\s*(bill\s*)?settlements/i.test(label) && valF === 0) { currentSection = "B"; continue; }
      if (/section\s*c|asset\s*(&|and)?\s*investment\s*transfers|asset\s*transfers/i.test(label) && valF === 0) { currentSection = "C"; continue; }
      if (/section\s*d|len-den\s*&?\s*team\s*pass-through/i.test(label) && valF === 0) { currentSection = "D"; continue; }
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
      }
    }

    const totalIncome = Number(earn.getRange("C3").getValue()) || 0;
    const f3Val = Number(exp.getRange("F3").getValue()) || 0;
    const finalTrueExpenses = trueExpenses !== null ? trueExpenses : (sumTrue > 0 ? sumTrue : f3Val);
    const netSurplus = totalIncome - finalTrueExpenses;

    const confLast = Math.max(5, conf.getLastRow());
    const confRows = conf.getRange(5, 1, Math.max(1, Math.min(80, confLast - 4)), 9).getValues()
      .map((r, i) => ({ rowNumber: 5 + i, cols: r }));
    const pendingItems = confRows.filter(x => {
      const st = String(x.cols[8] || "").trim();
      return x.cols[0] && (!st || /pending|confirm/i.test(st));
    });

    const bankAccounts = sav.getRange(16, 1, 5, 7).getValues().map((r, i) => ({ rowNumber: 16 + i, cols: r }));
    const activeFDs = sav.getRange(24, 1, 10, 7).getValues().map((r, i) => ({ rowNumber: 24 + i, cols: r }));
    const bankCash = bankAccounts.reduce((s, r) => s + (Number(String(r.cols[3]).replace(/[^\d.-]/g, "")) || 0), 0);

    let creditCards = [], wallets = [], commitments = [], activeLenDen = [];
    if (ccSheet) {
      creditCards = ccSheet.getRange(3, 1, 6, 8).getValues().map((r, i) => ({ rowNumber: 3 + i, cols: r }));
      wallets = ccSheet.getRange(12, 1, 3, 5).getValues().map((r, i) => ({ rowNumber: 12 + i, cols: r }));
      commitments = ccSheet.getRange(18, 1, 3, 7).getValues().map((r, i) => ({ rowNumber: 18 + i, cols: r }));
      activeLenDen = ccSheet.getRange(24, 1, 5, 7).getValues().map((r, i) => ({ rowNumber: 24 + i, cols: r }));
    }

    const amazonPay = wallets.length ? (Number(wallets[0].cols[2]) || 0) : 312.03;
    const baseGainRuchi = wallets[1] ? Number(wallets[1].cols[2]) || 4580.71 : 4580.71;
    const baseGainRajeev = wallets[2] ? Number(wallets[2].cols[2]) || 6330.14 : 6330.14;
    const baseDate = new Date("2026-12-25T00:00:00+05:30");
    const daysElapsed = Math.max(0, Math.floor((new Date() - baseDate) / 86400000));
    const totalFDs = Number(sav.getRange("D7").getValue()) || 900000;
    const fdGains = Number((baseGainRuchi + baseGainRajeev + (daysElapsed * (totalFDs * 0.0825 / 365))).toFixed(2));
    const totalLiquidCash = bankCash + amazonPay;
    const ppfTotal = Number(sav.getRange("D8").getValue()) || 30573;
    const iBricxTotal = Number(sav.getRange("D9").getValue()) || 11890;

    const totalCCLimit = creditCards.reduce((s, c) => s + (Number(c.cols[3]) || 0), 0);
    const totalCCAvail = creditCards.reduce((s, c) => s + (Number(c.cols[4]) || 0), 0);
    const totalCCDue = creditCards.reduce((s, c) => s + (Number(c.cols[6]) || 0), 0);
    const totalCCUsed = creditCards.reduce((s, c) => s + (Number(c.cols[5]) || 0), 0);

    let totalReceivable = 0, totalPayable = 0;
    activeLenDen.forEach(item => {
      const dir = String(item.cols[2] || "");
      const net = Number(item.cols[5]) || 0;
      if (/receive/i.test(dir)) totalReceivable += net;
      else if (/give|payable/i.test(dir)) totalPayable += net;
    });

    const netWorth = totalLiquidCash + totalFDs + fdGains + ppfTotal + iBricxTotal + totalReceivable - totalPayable - totalCCUsed;

    return jsonOut({
      ok: true,
      updatedAt: new Date().toISOString(),
      kpis: {
        rajeevIncome: earn.getRange("E3").getValue(),
        ruchiIncome: earn.getRange("G3").getValue(),
        totalIncome: totalIncome,
        totalExpenses: finalTrueExpenses,
        netSurplus: netSurplus,
        liquidSavings: totalLiquidCash,
        activeFDs: totalFDs,
        fdAccruedGains: fdGains,
        ppfTotal: ppfTotal,
        iBricxTotal: iBricxTotal,
        totalCCLimit: totalCCLimit,
        totalCCAvailable: totalCCAvail,
        totalCCUsed: totalCCUsed,
        totalCCDue: totalCCDue,
        totalReceivable: totalReceivable,
        totalPayable: totalPayable,
        netWorth: netWorth,
        pendingConfirmations: pendingItems.length
      },
      bankAccounts: bankAccounts,
      activeFDsList: activeFDs,
      creditCards: creditCards,
      wallets: wallets,
      commitments: commitments,
      activeLenDen: activeLenDen,
      pendingItems: pendingItems,
      recentEarnings: earnRows.map(x => x.cols),
      earningsWithRows: earnRows
    });
  }
  return jsonOut({ ok: false, error: "Unknown action" });
}

function doPost(e) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const body = JSON.parse(e.postData.contents);
  const action = body.action;

  if (action === "ingestWebhook") {
    return ingestToPendingOnly(ss, body.person || "Rajeev", body.source || "Mobile SMS/App", String(body.text || ""));
  }

  if (action === "confirmAndApply") {
    return handleConfirmAndApply(ss, body);
  }

  if (action === "updateBankBalance") {
    const sav = ss.getSheetByName("Savings & Investments");
    const r = Number(body.rowNumber);
    const bal = Number(body.balance);
    sav.getRange(r, 4).setValue(bal);
    sav.getRange(r, 5).setValue(Utilities.formatDate(new Date(), "Asia/Kolkata", "dd-MMM-yyyy"));
    recalcLiquidSummary(sav);
    return jsonOut({ ok: true });
  }

  if (action === "updateCreditCard") {
    const cc = ss.getSheetByName("Credit Cards & EMIs");
    const r = Number(body.rowNumber);
    if (body.available !== undefined) cc.getRange(r, 5).setValue(Number(body.available));
    if (body.utilized !== undefined) cc.getRange(r, 6).setValue(Number(body.utilized));
    if (body.due !== undefined) cc.getRange(r, 7).setValue(Number(body.due));
    if (body.notes !== undefined) cc.getRange(r, 8).setValue(body.notes);
    return jsonOut({ ok: true });
  }

  if (action === "updateActiveLenDen") {
    const cc = ss.getSheetByName("Credit Cards & EMIs");
    const r = Number(body.rowNumber);
    const total = Number(body.total !== undefined ? body.total : cc.getRange(r, 4).getValue());
    const paid = Number(body.paid !== undefined ? body.paid : cc.getRange(r, 5).getValue());
    const net = Math.max(0, total - paid);
    cc.getRange(r, 4).setValue(total);
    cc.getRange(r, 5).setValue(paid);
    cc.getRange(r, 6).setValue(net);
    if (body.notes !== undefined) cc.getRange(r, 7).setValue(body.notes);
    return jsonOut({ ok: true, netPending: net });
  }

  if (action === "addEarning") {
    const sh = ss.getSheetByName("Earnings (FY 26-27)");
    const dt = body.date;
    sh.appendRow([dt, dt.slice(0, 7), body.person, body.client, Number(body.amount), body.bank, body.itrHead || "Business / Profession (44ADA)", body.remarks || "Mobile App Entry", "Mobile App"]);
    return jsonOut({ ok: true });
  }

  if (action === "addLenDen") {
    const sh = ss.getSheetByName("Personal Len-Den");
    const amt = Number(body.amount);
    sh.appendRow([body.date, body.person, body.bank, body.counterparty, body.type === "Received" ? "Received (In)" : "Given (Out)", body.type === "Received" ? amt : 0, body.type === "Given" ? amt : 0, body.remarks || "Mobile App Entry", "Due / Settlement", body.remarks || ""]);
    return jsonOut({ ok: true });
  }

  return jsonOut({ ok: false, error: "Unknown action" });
}

function ingestToPendingOnly(ss, person, source, text) {
  const amtMatch = text.match(/(?:INR|Rs\.?|₹)\s*([\d,]+(?:\.\d{1,2})?)/i);
  const amt = amtMatch ? Number(amtMatch[1].replace(/,/g, "")) : 0;
  if (!amt) return jsonOut({ ok: true, skipped: "No amount" });

  const isCredit = /credited|received|deposited|refund|you got paid/i.test(text) && !/debited|spent|paid to/i.test(text);
  const typeLabel = isCredit ? "Credit (In)" : "Debit (Out)";
  const today = Utilities.formatDate(new Date(), "Asia/Kolkata", "yyyy-MM-dd");

  const sh = ss.getSheetByName("Needs Confirmation");
  const lastRow = sh.getLastRow();
  if (lastRow >= 5) {
    const recent = sh.getRange(Math.max(5, lastRow - 24), 1, Math.min(25, lastRow - 4), 7).getValues();
    if (recent.some(r => String(r[0]).slice(0, 10) === today && Number(r[4]) === amt && String(r[6]).slice(0, 25) === text.slice(0, 25))) {
      return jsonOut({ ok: true, skipped: "Duplicate" });
    }
  }
  sh.appendRow([today, person, source, typeLabel, amt, "Pending Review (" + source + ")", text.slice(0, 140), "Confirm in Evening Review", "Pending"]);
  return jsonOut({ ok: true, pending: true, captured: amt, type: typeLabel });
}

function handleConfirmAndApply(ss, body) {
  const conf = ss.getSheetByName("Needs Confirmation");
  const r = Number(body.rowNumber);
  const targetType = String(body.targetType || "Dismiss");
  const amt = Number(body.amount || conf.getRange(r, 5).getValue() || 0);
  const person = String(body.person || conf.getRange(r, 2).getValue() || "Rajeev");
  const dt = String(body.date || conf.getRange(r, 1).getValue() || Utilities.formatDate(new Date(), "Asia/Kolkata", "yyyy-MM-dd")).slice(0, 10);
  const remarks = String(body.remarks || conf.getRange(r, 8).getValue() || "Confirmed via App");

  conf.getRange(r, 6).setValue(targetType);
  conf.getRange(r, 8).setValue(remarks);
  conf.getRange(r, 9).setValue("Confirmed: " + targetType);

  if (targetType === "Dismiss") return jsonOut({ ok: true, dismissed: true });

  if (targetType === "Income") {
    const earn = ss.getSheetByName("Earnings (FY 26-27)");
    earn.appendRow([dt, dt.slice(0, 7), person, body.counterparty || "Confirmed Income", amt, body.accountLabel || "Bank", "Business / Profession (44ADA)", remarks, "App Confirmed"]);
  } else if (targetType === "Len-Den Received" || targetType === "Len-Den Given") {
    const ld = ss.getSheetByName("Personal Len-Den");
    const isRec = targetType === "Len-Den Received";
    ld.appendRow([dt, person, body.accountLabel || "Bank", body.counterparty || "Len-Den", isRec ? "Received (In)" : "Given (Out)", isRec ? amt : 0, isRec ? 0 : amt, remarks, "Confirmed", remarks]);
    if (body.lenDenRow) {
      const cc = ss.getSheetByName("Credit Cards & EMIs");
      const lr = Number(body.lenDenRow);
      const total = Number(cc.getRange(lr, 4).getValue()) || 0;
      const paid = Number(cc.getRange(lr, 5).getValue()) || 0;
      const newPaid = paid + amt;
      cc.getRange(lr, 5).setValue(newPaid);
      cc.getRange(lr, 6).setValue(Math.max(0, total - newPaid));
    }
  }

  if (body.bankRow) {
    const sav = ss.getSheetByName("Savings & Investments");
    const br = Number(body.bankRow);
    const cur = Number(String(sav.getRange(br, 4).getValue()).replace(/[^\d.-]/g, "")) || 0;
    const delta = (targetType === "Income" || targetType === "Len-Den Received") ? amt : -amt;
    sav.getRange(br, 4).setValue(Math.max(0, cur + delta));
    sav.getRange(br, 5).setValue(Utilities.formatDate(new Date(), "Asia/Kolkata", "dd-MMM-yyyy"));
    recalcLiquidSummary(sav);
  }

  if (body.ccRow) {
    const cc = ss.getSheetByName("Credit Cards & EMIs");
    const cr = Number(body.ccRow);
    const limit = Number(cc.getRange(cr, 4).getValue()) || 0;
    const avail = Number(cc.getRange(cr, 5).getValue()) || 0;
    const used = Number(cc.getRange(cr, 6).getValue()) || 0;
    const due = Number(cc.getRange(cr, 7).getValue()) || 0;
    if (targetType === "CC Spend") {
      cc.getRange(cr, 5).setValue(Math.max(0, avail - amt));
      cc.getRange(cr, 6).setValue(used + amt);
    } else if (targetType === "CC Bill Pay") {
      cc.getRange(cr, 5).setValue(Math.min(limit, avail + amt));
      cc.getRange(cr, 6).setValue(Math.max(0, used - amt));
      cc.getRange(cr, 7).setValue(Math.max(0, due - amt));
    }
  }

  return jsonOut({ ok: true, confirmed: targetType });
}

function recalcLiquidSummary(sav) {
  const rows = sav.getRange(16, 1, 5, 4).getValues();
  let raj = 0, ruc = 0;
  rows.forEach(r => {
    const val = Number(String(r[3]).replace(/[^\d.-]/g, "")) || 0;
    if (/rajeev/i.test(String(r[0]))) raj += val;
    else ruc += val;
  });
  sav.getRange("B6").setValue(raj);
  sav.getRange("C6").setValue(ruc);
  sav.getRange("D6").setValue(raj + ruc);
}

function jsonOut(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

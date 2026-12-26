const SPREADSHEET_ID = "1o-JsIh3L0bxdk4AEsaVR-yh70WmpRn6ktGGRSAKOneQ";

function doGet(e) {
  const action = e && e.parameter && e.parameter.action;
  if (!action) {
    return HtmlService.createHtmlOutputFromFile("Index")
      .setTitle("R&R Cashbook — FY 26-27 Portfolio & Ledger")
      .addMetaTag("viewport", "width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no");
  }

  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  if (action === "summary") {
    const earn = ss.getSheetByName("Earnings (FY 26-27)");
    const exp = ss.getSheetByName("Expenses & Outflows (FY 26-27)");
    const expMaster = ss.getSheetByName("Backend: Master Expenses (FY 26-27)");
    const conf = ss.getSheetByName("Needs Confirmation");
    const ld = ss.getSheetByName("Personal Len-Den");
    const sav = ss.getSheetByName("Savings & Investments");
    const ccSheet = ss.getSheetByName("Credit Cards & EMIs");
    const monSheet = ss.getSheetByName("Monthly Breakdown (FY 26-27)");

    const earnLast = Math.max(6, earn.getLastRow());
    const earnRows = earn.getRange(6, 1, Math.max(1, Math.min(120, earnLast - 5)), 9).getValues()
      .map((r, i) => ({ rowNumber: 6 + i, cols: r })).filter(x => x.cols[0]).reverse();

    const expLast = Math.max(5, exp.getLastRow());
    const expAll = exp.getRange(1, 1, expLast, 6).getValues();
    const expSummaryRows = exp.getRange(5, 1, Math.max(1, expLast - 4), 6).getValues();

    let trueExpenses = null, sumTrue = 0, rajExp = 0, rucExp = 0, currentSection = "";
    for (let i = 0; i < expAll.length; i++) {
      const colA = String(expAll[i][0] || "").trim();
      const colB = String(expAll[i][1] || "").trim();
      const label = (colA + " " + colB).trim();
      const valF = Number(expAll[i][5]) || 0;
      if (!label) continue;
      if (/section\s*a|true\s*(business\s*&\s*personal\s*)?expenses/i.test(label) && valF === 0) { currentSection = "A"; continue; }
      if (/section\s*[bcd]/i.test(label) && valF === 0) { currentSection = "OTHER"; continue; }
      if (/^(total|subtotal)/i.test(colA) || /^(total|subtotal)/i.test(colB) || /section\s*[abcd]\s*total/i.test(label)) {
        if (/true\s*exp|section\s*a/i.test(label) && valF > 0) {
          trueExpenses = valF;
          if (!rajExp && !rucExp) {
            rajExp = (Number(expAll[i][2]) || 0) + (Number(expAll[i][3]) || 0);
            rucExp = Number(expAll[i][4]) || 0;
          }
          break;
        }
        continue;
      }
      if (i >= 4 && valF > 0 && currentSection === "A") {
        sumTrue += valF;
        rajExp += (Number(expAll[i][2]) || 0) + (Number(expAll[i][3]) || 0);
        rucExp += Number(expAll[i][4]) || 0;
      }
    }

    let recentExpenses = [];
    ["Backend: Rajeev SBI (FY 26-27)", "Backend: Ruchi HDFC (FY 26-27)", "Backend: Rajeev STANC (Apr-Sep 26)"].forEach(sName => {
      const sh = ss.getSheetByName(sName);
      if (!sh) return;
      const last = sh.getLastRow();
      if (last < 3) return;
      const vals = sh.getRange(3, 1, last - 2, 12).getValues();
      vals.forEach((r, idx) => {
        const flow = String(r[6] || "");
        const deb = Number(String(r[11] || 0).replace(/[^\d.-]/g, "")) || 0;
        if (r[0] && deb > 0 && /expense|emi|rent|medical|shopping|food|travel|fuel|insurance|bill/i.test(flow + " " + String(r[7] || ""))) {
          const dtStr = (r[0] instanceof Date) ? Utilities.formatDate(r[0], "Asia/Kolkata", "yyyy-MM-dd") : String(r[0]).slice(0, 10);
          recentExpenses.push({
            sheetName: sName,
            rowNumber: 3 + idx,
            cols: [dtStr, String(r[2] || ""), String(r[7] || r[6] || "Expense"), String(r[8] || r[9] || "Expense"), deb, String(r[3] || ""), String(r[9] || ""), String(r[6] || "")]
          });
        }
      });
    });
    recentExpenses.sort((a, b) => String(b.cols[0]).localeCompare(String(a.cols[0])));
    recentExpenses = recentExpenses.slice(0, 120);

    let monthlyRows = [];
    if (monSheet) {
      const mLast = Math.min(20, monSheet.getLastRow());
      monthlyRows = monSheet.getRange(4, 1, Math.max(1, mLast - 3), 8).getValues().filter(r => r[0]);
    }

    const totalIncome = Number(earn.getRange("C3").getValue()) || 0;
    const f3Val = Number(exp.getRange("F3").getValue()) || 0;
    const finalTrueExpenses = trueExpenses !== null ? trueExpenses : (sumTrue > 0 ? sumTrue : f3Val);

    const confLast = Math.max(5, conf.getLastRow());
    const confRows = conf.getRange(5, 1, Math.max(1, Math.min(100, confLast - 4)), 9).getValues()
      .map((r, i) => ({ rowNumber: 5 + i, cols: r }));
    const pendingItems = confRows.filter(x => x.cols[0] && /^pending$/i.test(String(x.cols[8] || "").trim()));

    const ldLast = Math.max(20, ld.getLastRow());
    const ldLedger = ld.getRange(Math.max(20, ldLast - 49), 1, Math.min(50, ldLast - 19), 10).getValues()
      .map((r, i) => ({ rowNumber: Math.max(20, ldLast - 49) + i, cols: r })).filter(x => x.cols[0]).reverse();

    const savSections = parseSavSections(sav);
    const bankAccounts = savSections.banks;
    const activeFDs = savSections.fds;
    const bankCash = bankAccounts.reduce((s, r) => s + (Number(String(r.cols[3]).replace(/[^\d.-]/g, "")) || 0), 0);
    const totalFDs = activeFDs.reduce((s, r) => s + (Number(String(r.cols[3]).replace(/[^\d.-]/g, "")) || 0), 0) || 900000;

    const ccSections = parseCCSections(ccSheet);
    const creditCards = ccSections.cards;
    const wallets = ccSections.wallets;
    const comSheet = ss.getSheetByName("Commitments & LIC");
    let commitments = ccSections.commitments;
    if (comSheet && comSheet.getLastRow() >= 3) {
      commitments = comSheet.getRange(3, 1, comSheet.getLastRow() - 2, 7).getValues()
        .map((r, i) => ({ rowNumber: 3 + i, sheetName: "Commitments & LIC", cols: r })).filter(x => x.cols[0]);
    }
    const activeLenDen = ccSections.dues;

    const walletCash = wallets.filter(w => /amazon/i.test(String(w.cols[1]))).reduce((s, w) => s + (Number(w.cols[2]) || 0), 0);
    const baseDate = new Date("2026-12-25T00:00:00+05:30");
    const daysElapsed = Math.max(0, Math.floor((new Date() - baseDate) / 86400000));
    const fdGains = Number((10910.85 + (daysElapsed * (totalFDs * 0.0825 / 365))).toFixed(2));
    const totalLiquidCash = bankCash + walletCash;
    const ppfTotal = savSections.ppfVal || 30573;
    const iBricxTotal = savSections.ibricxVal || 11890;

    const totalCCLimit = creditCards.reduce((s, c) => s + (Number(c.cols[3]) || 0), 0);
    const totalCCAvail = creditCards.reduce((s, c) => s + (Number(c.cols[4]) || 0), 0);
    const totalCCDue = creditCards.reduce((s, c) => s + (Number(c.cols[6]) || 0), 0);
    const totalCCUsed = creditCards.reduce((s, c) => s + (Number(c.cols[5]) || 0), 0);

    let totalReceivable = 0, totalPayable = 0;
    activeLenDen.forEach(item => {
      const net = Number(item.cols[5]) || 0;
      if (/receive/i.test(String(item.cols[2] || ""))) totalReceivable += net;
      else totalPayable += net;
    });

    const netWorth = totalLiquidCash + totalFDs + fdGains + ppfTotal + iBricxTotal + totalReceivable - totalPayable - totalCCUsed;

    return jsonOut({
      ok: true,
      updatedAt: new Date().toISOString(),
      kpis: {
        rajeevIncome: Number(earn.getRange("E3").getValue()) || 0,
        ruchiIncome: Number(earn.getRange("G3").getValue()) || 0,
        totalIncome: totalIncome,
        deccanTotal: Number(earn.getRange("I3").getValue()) || 0,
        outlierTotal: Number(earn.getRange("C4").getValue()) || 0,
        scalerTotal: Number(earn.getRange("E4").getValue()) || 0,
        totalExpenses: finalTrueExpenses,
        rajeevExpenses: rajExp,
        ruchiExpenses: rucExp,
        netSurplus: totalIncome - finalTrueExpenses,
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
      lenDenWithRows: ldLedger,
      pendingItems: pendingItems,
      earningsWithRows: earnRows,
      expensesSummary: expSummaryRows,
      recentExpenses: recentExpenses,
      monthlyBreakdown: monthlyRows
    });
  }
  return jsonOut({ ok: false, error: "Unknown action" });
}

function parseSavSections(sav) {
  const vals = sav.getDataRange().getValues();
  let mode = "", banks = [], fds = [], banksEnd = 16, fdsEnd = 29;
  let liquidRow = 4, fdSumRow = 5, ppfRow = 6, ibricxRow = 7, ppfVal = 0, ibricxVal = 0;
  for (let i = 0; i < vals.length; i++) {
    const a = String(vals[i][0] || "").trim();
    if (/liquid bank/i.test(a)) liquidRow = i + 1;
    if (/fixed deposits\s*\(active\)/i.test(a)) fdSumRow = i + 1;
    if (/public provident fund/i.test(a)) { ppfRow = i + 1; ppfVal = Number(String(vals[i][3]).replace(/[^\d.-]/g, "")) || 0; }
    if (/ibricx|iwebricks/i.test(a) && i < 12) { ibricxRow = i + 1; ibricxVal = Number(String(vals[i][3]).replace(/[^\d.-]/g, "")) || 0; }
    if (/2\.\s*bank savings/i.test(a)) { mode = "BANKS_HDR"; continue; }
    if (/3\.\s*suryoday/i.test(a)) { mode = "FDS_HDR"; continue; }
    if (/4\.\s*ppf/i.test(a)) { mode = ""; continue; }
    if (mode === "BANKS_HDR") { mode = "BANKS"; continue; }
    if (mode === "FDS_HDR") { mode = "FDS"; continue; }
    if (mode === "BANKS") {
      if (!a) { mode = ""; continue; }
      banks.push({ rowNumber: i + 1, cols: vals[i].slice(0, 7) });
      banksEnd = i + 1;
    } else if (mode === "FDS") {
      if (!a) { mode = ""; continue; }
      fds.push({ rowNumber: i + 1, cols: vals[i].slice(0, 7) });
      fdsEnd = i + 1;
    }
  }
  return { banks, fds, banksEnd, fdsEnd, liquidRow, fdSumRow, ppfRow, ibricxRow, ppfVal, ibricxVal };
}

function parseCCSections(ccSheet) {
  if (!ccSheet) return { cards: [], wallets: [], commitments: [], dues: [], cardsEnd: 8, walletsEnd: 15, comEnd: 21, duesEnd: 29 };
  const vals = ccSheet.getDataRange().getValues();
  let mode = "", cards = [], wallets = [], commitments = [], dues = [];
  let cardsEnd = 8, walletsEnd = 15, comEnd = 21, duesEnd = 29;
  for (let i = 0; i < vals.length; i++) {
    const a = String(vals[i][0] || "").trim();
    const b = String(vals[i][1] || "").trim();
    if (a === "Owner" && /bank/i.test(b)) { mode = "CARDS"; continue; }
    if (/wallets\s*&/i.test(a)) { mode = "WALLETS_HDR"; continue; }
    if (/monthly recurring/i.test(a)) { mode = "COM_HDR"; continue; }
    if (/active (len-den|receivables)/i.test(a)) { mode = "DUES_HDR"; continue; }
    if (mode === "WALLETS_HDR") { mode = "WALLETS"; continue; }
    if (mode === "COM_HDR") { mode = "COM"; continue; }
    if (mode === "DUES_HDR") { mode = "DUES"; continue; }
    if (mode === "CARDS") {
      if (!a) { mode = ""; continue; }
      cards.push({ rowNumber: i + 1, cols: vals[i].slice(0, 8) }); cardsEnd = i + 1;
    } else if (mode === "WALLETS") {
      if (!a) { mode = ""; continue; }
      wallets.push({ rowNumber: i + 1, cols: vals[i].slice(0, 5) }); walletsEnd = i + 1;
    } else if (mode === "COM") {
      if (!a) { mode = ""; continue; }
      commitments.push({ rowNumber: i + 1, cols: vals[i].slice(0, 7) }); comEnd = i + 1;
    } else if (mode === "DUES") {
      if (!a) { mode = ""; continue; }
      dues.push({ rowNumber: i + 1, cols: vals[i].slice(0, 7) }); duesEnd = i + 1;
    }
  }
  return { cards, wallets, commitments, dues, cardsEnd, walletsEnd, comEnd, duesEnd };
}

function insertRowInSection(sheet, afterRow, rowValues) {
  sheet.insertRowAfter(afterRow);
  sheet.getRange(afterRow + 1, 1, 1, rowValues.length).setValues([rowValues]);
}

function doPost(e) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const body = JSON.parse(e.postData.contents);
  const action = body.action;

  if (action === "ingestWebhook") return ingestToPendingOnly(ss, body.person || "Rajeev", body.source || "Mobile SMS/App", String(body.text || ""));
  if (action === "confirmAndApply") return handleConfirmAndApply(ss, body);

  if (action === "updateBankBalance") {
    const sav = ss.getSheetByName("Savings & Investments");
    const r = Number(body.rowNumber);
    sav.getRange(r, 4).setValue(Number(body.balance));
    sav.getRange(r, 5).setValue(Utilities.formatDate(new Date(), "Asia/Kolkata", "dd-MMM-yyyy"));
    recalcLiquidSummary(sav);
    return jsonOut({ ok: true });
  }

  if (action === "addBank") {
    const sav = ss.getSheetByName("Savings & Investments");
    const sec = parseSavSections(sav);
    const dt = Utilities.formatDate(new Date(), "Asia/Kolkata", "dd-MMM-yyyy");
    insertRowInSection(sav, sec.banksEnd, [body.person || "Rajeev", body.bankName, body.ifsc || "-", Number(body.balance) || 0, dt, "Active", body.notes || "Added via App"]);
    recalcLiquidSummary(sav);
    return jsonOut({ ok: true });
  }

  if (action === "addFD") {
    const sav = ss.getSheetByName("Savings & Investments");
    const sec = parseSavSections(sav);
    insertRowInSection(sav, sec.fdsEnd, [body.fdNo || "NEW-FD", body.person || "Rajeev", body.openDate || "", Number(body.principal) || 0, (body.roi || "8.25") + "%", "Active", body.notes || "Added via App"]);
    const updated = parseSavSections(sav);
    const fStart = updated.fds.length ? updated.fds[0].rowNumber : 20;
    const fEnd = updated.fdsEnd || 29;
    sav.getRange(updated.fdSumRow, 2).setFormula(`=SUMIF(B${fStart}:B${fEnd},"Rajeev",D${fStart}:D${fEnd})`);
    sav.getRange(updated.fdSumRow, 3).setFormula(`=SUMIF(B${fStart}:B${fEnd},"Ruchi",D${fStart}:D${fEnd})`);
    sav.getRange(updated.fdSumRow, 4).setFormula(`=B${updated.fdSumRow}+C${updated.fdSumRow}`);
    return jsonOut({ ok: true });
  }

  if (action === "addCreditCard") {
    const cc = ss.getSheetByName("Credit Cards & EMIs");
    const sec = parseCCSections(cc);
    const lim = Number(body.limit) || 0, avail = Number(body.available !== undefined ? body.available : lim), due = Number(body.due) || 0;
    const newRow = sec.cardsEnd + 1;
    insertRowInSection(cc, sec.cardsEnd, [body.person || "Rajeev", body.bank, body.last4 || "0000", lim, avail, `=MAX(0,D${newRow}-E${newRow})`, due, body.notes || "Added via App"]);
    return jsonOut({ ok: true });
  }

  if (action === "addCommitment") {
    const comSh = ss.getSheetByName("Commitments & LIC");
    if (comSh) {
      comSh.appendRow([body.person || "Rajeev", body.name, Number(body.amount) || 0, body.dueDay || "Yearly", body.frequency || "Recurring", body.type || "Insurance / LIC", body.notes || "Added via App"]);
    } else {
      const cc = ss.getSheetByName("Credit Cards & EMIs");
      const sec = parseCCSections(cc);
      insertRowInSection(cc, sec.comEnd, [body.person || "Rajeev", body.name, Number(body.amount) || 0, body.dueDay || "Yearly", body.frequency || "Recurring", body.type || "Insurance / LIC", body.notes || "Added via App"]);
    }
    return jsonOut({ ok: true });
  }

  if (action === "addDueParty") {
    const cc = ss.getSheetByName("Credit Cards & EMIs");
    const sec = parseCCSections(cc);
    const tot = Number(body.total) || 0;
    const newRow = sec.duesEnd + 1;
    insertRowInSection(cc, sec.duesEnd, [body.counterparty, body.person || "Rajeev", body.direction || "To Receive (Asset)", tot, 0, `=MAX(0,D${newRow}-E${newRow})`, body.notes || "Added via App"]);
    return jsonOut({ ok: true });
  }

  if (action === "addWallet") {
    const cc = ss.getSheetByName("Credit Cards & EMIs");
    const sec = parseCCSections(cc);
    const bal = Number(body.balance) || 0;
    insertRowInSection(cc, sec.walletsEnd, [body.person || "Rajeev", body.name || "Wallet", bal, bal, body.notes || "Active Wallet"]);
    return jsonOut({ ok: true });
  }

  if (action === "updateCommitment") {
    const cc = ss.getSheetByName(body.sheetName || "Commitments & LIC") || ss.getSheetByName("Credit Cards & EMIs");
    const r = Number(body.rowNumber);
    if (body.name !== undefined) cc.getRange(r, 2).setValue(body.name);
    if (body.amount !== undefined) cc.getRange(r, 3).setValue(Number(body.amount));
    if (body.dueDay !== undefined) cc.getRange(r, 4).setValue(body.dueDay);
    if (body.frequency !== undefined) cc.getRange(r, 5).setValue(body.frequency);
    if (body.type !== undefined) cc.getRange(r, 6).setValue(body.type);
    if (body.notes !== undefined) cc.getRange(r, 7).setValue(body.notes);
    return jsonOut({ ok: true });
  }

  if (action === "deleteRow") {
    const allowed = ["Commitments & LIC", "Credit Cards & EMIs", "Savings & Investments", "Earnings (FY 26-27)", "Backend: Master Expenses (FY 26-27)", "Personal Len-Den"];
    if (allowed.indexOf(body.sheetName) === -1) return jsonOut({ ok: false, error: "Invalid sheet" });
    const sh = ss.getSheetByName(body.sheetName);
    const r = Number(body.rowNumber);
    if (sh && r >= 2) sh.deleteRow(r);
    if (body.sheetName === "Savings & Investments") {
      if (body.kind === "bank") recalcLiquidSummary(sh);
      if (body.kind === "fd") {
        const updated = parseSavSections(sh);
        const fStart = updated.fds.length ? updated.fds[0].rowNumber : 20;
        const fEnd = updated.fdsEnd || 29;
        sh.getRange(updated.fdSumRow, 2).setFormula(`=SUMIF(B${fStart}:B${fEnd},"Rajeev",D${fStart}:D${fEnd})`);
        sh.getRange(updated.fdSumRow, 3).setFormula(`=SUMIF(B${fStart}:B${fEnd},"Ruchi",D${fStart}:D${fEnd})`);
        sh.getRange(updated.fdSumRow, 4).setFormula(`=B${updated.fdSumRow}+C${updated.fdSumRow}`);
      }
    }
    return jsonOut({ ok: true });
  }

  if (action === "updateWalletBalance") {
    const cc = ss.getSheetByName("Credit Cards & EMIs");
    const r = Number(body.rowNumber);
    const bal = Number(body.balance);
    cc.getRange(r, 3).setValue(bal);
    cc.getRange(r, 4).setValue(bal);
    return jsonOut({ ok: true });
  }

  if (action === "updateInvestment") {
    const sav = ss.getSheetByName("Savings & Investments");
    const sec = parseSavSections(sav);
    if (body.ppf !== undefined) { sav.getRange(sec.ppfRow, 2).setValue(Number(body.ppf)); sav.getRange(sec.ppfRow, 4).setFormula(`=B${sec.ppfRow}+C${sec.ppfRow}`); }
    if (body.iBricx !== undefined) { sav.getRange(sec.ibricxRow, 2).setValue(Number(body.iBricx)); sav.getRange(sec.ibricxRow, 4).setFormula(`=B${sec.ibricxRow}+C${sec.ibricxRow}`); }
    return jsonOut({ ok: true });
  }

  if (action === "updateCreditCard") {
    const cc = ss.getSheetByName("Credit Cards & EMIs");
    const r = Number(body.rowNumber);
    if (body.limit !== undefined) cc.getRange(r, 4).setValue(Number(body.limit));
    if (body.available !== undefined) cc.getRange(r, 5).setValue(Number(body.available));
    else if (body.utilized !== undefined) {
      const lim = Number(cc.getRange(r, 4).getValue()) || 0;
      cc.getRange(r, 5).setValue(Math.max(0, lim - Number(body.utilized)));
    }
    cc.getRange(r, 6).setFormula(`=MAX(0,D${r}-E${r})`);
    if (body.due !== undefined) cc.getRange(r, 7).setValue(Number(body.due));
    if (body.notes !== undefined) cc.getRange(r, 8).setValue(body.notes);
    return jsonOut({ ok: true });
  }

  if (action === "updateActiveLenDen") {
    const cc = ss.getSheetByName("Credit Cards & EMIs");
    const r = Number(body.rowNumber);
    const total = Number(body.total !== undefined ? body.total : cc.getRange(r, 4).getValue());
    const paid = Number(body.paid !== undefined ? body.paid : cc.getRange(r, 5).getValue());
    cc.getRange(r, 4).setValue(total);
    cc.getRange(r, 5).setValue(paid);
    cc.getRange(r, 6).setFormula(`=MAX(0,D${r}-E${r})`);
    if (body.notes !== undefined) cc.getRange(r, 7).setValue(body.notes);
    return jsonOut({ ok: true, netPending: Math.max(0, total - paid) });
  }

  if (action === "addEarning") {
    const sh = ss.getSheetByName("Earnings (FY 26-27)");
    const dt = body.date;
    sh.appendRow([dt, dt.slice(0, 7), body.person, body.client, Number(body.amount), body.bank, body.category || "Business / Profession (44ADA)", body.remarks || "App Entry", "Mobile App"]);
    return jsonOut({ ok: true });
  }

  if (action === "editEarning") {
    const sh = ss.getSheetByName("Earnings (FY 26-27)");
    const r = Number(body.rowNumber);
    if (body.date) { sh.getRange(r, 1).setValue(body.date); sh.getRange(r, 2).setValue(body.date.slice(0, 7)); }
    if (body.person) sh.getRange(r, 3).setValue(body.person);
    if (body.client) sh.getRange(r, 4).setValue(body.client);
    if (body.amount !== undefined) sh.getRange(r, 5).setValue(Number(body.amount));
    if (body.bank) sh.getRange(r, 6).setValue(body.bank);
    if (body.remarks !== undefined) sh.getRange(r, 8).setValue(body.remarks);
    return jsonOut({ ok: true });
  }

  if (action === "addExpense") {
    const isRuchi = /ruchi/i.test(String(body.person || ""));
    const sh = ss.getSheetByName(isRuchi ? "Backend: Ruchi HDFC (FY 26-27)" : "Backend: Rajeev SBI (FY 26-27)");
    const dt = String(body.date || Utilities.formatDate(new Date(), "Asia/Kolkata", "yyyy-MM-dd"));
    if (sh) sh.appendRow([dt, dt.slice(0, 7), body.person || "Rajeev", isRuchi ? "HDFC Bank" : "SBI", isRuchi ? "50100310323546" : "41996631743", "Debit", "Personal Expense", body.category || "Personal Expense", body.merchant || "Expense", body.remarks || body.merchant || "App Entry", 0, Number(body.amount) || 0, ""]);
    return jsonOut({ ok: true });
  }

  if (action === "addLenDen") {
    const sh = ss.getSheetByName("Personal Len-Den");
    const amt = Number(body.amount);
    const isRec = body.type === "Received";
    sh.appendRow([body.date, body.person, body.bank || "Bank", body.counterparty, isRec ? "Received (In)" : "Given (Out)", isRec ? amt : 0, isRec ? 0 : amt, body.remarks || "App Entry", "Active", body.remarks || ""]);
    if (body.lenDenRow) {
      const cc = ss.getSheetByName("Credit Cards & EMIs");
      const lr = Number(body.lenDenRow);
      const total = Number(cc.getRange(lr, 4).getValue()) || 0;
      const paid = Number(cc.getRange(lr, 5).getValue()) || 0;
      const newPaid = paid + amt;
      cc.getRange(lr, 5).setValue(newPaid);
      cc.getRange(lr, 6).setValue(Math.max(0, total - newPaid));
    }
    return jsonOut({ ok: true });
  }

  return jsonOut({ ok: false, error: "Unknown action" });
}

function smartDetectMeta(text, person, source) {
  const t = String(text || "");
  const isCredit = /credited|received|deposited|refund|cashback|you got paid/i.test(t) && !/debited|spent|paid to|sent\b/i.test(t);

  // Detect Category
  let category = isCredit ? "Business / Freelance (44ADA)" : "Personal Expense";
  if (/petrol|diesel|fuel|hpcl|bpcl|iocl|indian oil|bharat petroleum|shell|nayara|pump/i.test(t)) category = "Fuel & Vehicle";
  else if (/swiggy|zomato|blinkit|zepto|instamart|bigbasket|dmart|grocer|supermarket|kirana|restaurant|cafe|hotel|tea|coffee|bakery|pizza|dominos|kfc/i.test(t)) category = "Groceries & Dining";
  else if (/uber|ola|rapido|irctc|rail|indigo|air india|flight|metro|bus|fastag|toll|parking/i.test(t)) category = "Travel";
  else if (/apollo|pharma|medplus|1mg|netmeds|hospital|clinic|doctor|diagnostic|lab|medical|chemist/i.test(t)) category = "Medical";
  else if (/jio|airtel|vi\b|vodafone|bsnl|electricity|mpcz|bescom|tata power|gas|indane|bharatgas|broadband|wifi|fiber|recharge|dth/i.test(t)) category = "Rent & Bills";
  else if (/amazon|flipkart|myntra|ajio|meesho|nykaa|croma|reliance digital|decathlon/i.test(t)) category = "Shopping";
  else if (/lic\b|life insurance|policybazaar|acko|ergo|star health/i.test(t)) category = "Insurance / LIC";
  else if (/ppf|suryoday.*fd|fixed deposit/i.test(t)) category = "PPF / FD Transfer";

  // Detect Card or Bank Account hint
  let accountHint = source || "UPI / Bank";
  if (/8602|suryoday.*(rupay|cc|card|credit)/i.test(t)) accountHint = "Suryoday RuPay CC (8602)";
  else if (/9464|axis.*(card|cc|credit)/i.test(t)) accountHint = "Axis Bank CC (9464)";
  else if (/5145|7042|hdfc.*(card|cc|credit)/i.test(t)) accountHint = "HDFC Bank CC (5145)";
  else if (/2104/.test(t)) accountHint = "ICICI Bank CC (2104)";
  else if (/9002/.test(t)) accountHint = "ICICI Bank CC (9002)";
  else if (/idfc.*(card|cc|credit)/i.test(t)) accountHint = "IDFC First CC";
  else if (/1743|41996631743/.test(t) || (/sbi/i.test(t) && /rajeev/i.test(person))) accountHint = "SBI (1743)";
  else if (/8561|32764248561/.test(t) || (/sbi/i.test(t) && /ruchi/i.test(person))) accountHint = "SBI (8561)";
  else if (/3546|50100310323546|hdfc/i.test(t)) accountHint = "HDFC Bank (3546)";
  else if (/8358|ippb/i.test(t)) accountHint = "IPPB (8358)";
  else if (/amazon pay/i.test(t)) accountHint = "Amazon Pay Wallet";

  // Detect Target Action
  let targetType = isCredit ? "Income" : "Expense";
  if (/cred\b.*(bill|card)|cc bill|credit card bill/i.test(t)) targetType = "CC Bill Pay";
  else if (!isCredit && /CC \(/.test(accountHint)) targetType = "CC Spend";
  else if (/ppf|fixed deposit/i.test(t)) targetType = "PPF / FD Transfer";
  else if (/prachi|nihal|sakshi|harish|saurabh|vikash|ghantu/i.test(t)) targetType = isCredit ? "Len-Den Received" : "Len-Den Given";

  // Extract clean merchant/counterparty if present
  const mMatch = t.match(/(?:paid to|to|at|from)\s+([A-Za-z0-9 &._-]{3,32})/i);
  const merchant = mMatch ? mMatch[1].trim() : category;

  return { isCredit, typeLabel: isCredit ? "Credit (In)" : "Debit (Out)", category, accountHint, targetType, merchant };
}

function ingestToPendingOnly(ss, person, source, text) {
  const amtMatch = text.match(/(?:INR|Rs\.?|₹)\s*([\d,]+(?:\.\d{1,2})?)/i);
  const amt = amtMatch ? Number(amtMatch[1].replace(/,/g, "")) : 0;
  if (!amt) return jsonOut({ ok: true, skipped: "No amount" });

  const meta = smartDetectMeta(text, person, source);
  const nowIst = Utilities.formatDate(new Date(), "Asia/Kolkata", "yyyy-MM-dd HH:mm");
  const today = nowIst.slice(0, 10);

  const sh = ss.getSheetByName("Needs Confirmation");
  const lastRow = sh.getLastRow();
  if (lastRow >= 5) {
    const recent = sh.getRange(Math.max(5, lastRow - 24), 1, Math.min(25, lastRow - 4), 7).getValues();
    if (recent.some(r => String(r[0]).slice(0, 10) === today && Number(r[4]) === amt && String(r[6]).slice(0, 25) === text.slice(0, 25))) {
      return jsonOut({ ok: true, skipped: "Duplicate" });
    }
  }
  sh.appendRow([nowIst, person, meta.accountHint, meta.typeLabel, amt, meta.category + " [" + meta.targetType + "]", text.slice(0, 160), meta.merchant, "Pending"]);
  return jsonOut({ ok: true, pending: true, captured: amt, type: meta.typeLabel, detected: meta });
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
    ss.getSheetByName("Earnings (FY 26-27)").appendRow([dt, dt.slice(0, 7), person, body.counterparty || "Confirmed Income", amt, body.accountLabel || "Bank", body.category || "Business / Profession (44ADA)", remarks, "App Confirmed"]);
  } else if (targetType === "Expense" || targetType === "CC Spend") {
    const isRuchi = /ruchi/i.test(person);
    const expM = ss.getSheetByName(isRuchi ? "Backend: Ruchi HDFC (FY 26-27)" : "Backend: Rajeev SBI (FY 26-27)");
    if (expM) expM.appendRow([dt, dt.slice(0, 7), person, body.accountLabel || (isRuchi ? "HDFC Bank" : "SBI"), "", "Debit", "Personal Expense", body.category || "Personal Expense", body.counterparty || remarks, remarks, 0, amt, ""]);
  } else if (targetType === "PPF / FD Transfer") {
    if (/ppf/i.test(remarks + " " + String(body.category || ""))) {
      const sav = ss.getSheetByName("Savings & Investments");
      const sec = parseSavSections(sav);
      const curPpf = sec.ppfVal || 0;
      sav.getRange(sec.ppfRow, 2).setValue(curPpf + amt);
      sav.getRange(sec.ppfRow, 4).setFormula(`=B${sec.ppfRow}+C${sec.ppfRow}`);
    }
  } else if (targetType === "Len-Den Received" || targetType === "Len-Den Given") {
    const ld = ss.getSheetByName("Personal Len-Den");
    const isRec = targetType === "Len-Den Received";
    ld.appendRow([dt, person, body.accountLabel || "Bank", body.counterparty || "Dues", isRec ? "Received (In)" : "Given (Out)", isRec ? amt : 0, isRec ? 0 : amt, remarks, "Confirmed", remarks]);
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
  const sec = parseSavSections(sav);
  const bStart = sec.banks.length ? sec.banks[0].rowNumber : 13;
  const bEnd = sec.banksEnd || 16;
  const r = sec.liquidRow || 4;
  sav.getRange(r, 2).setFormula(`=SUMIF(A${bStart}:A${bEnd},"Rajeev",D${bStart}:D${bEnd})`);
  sav.getRange(r, 3).setFormula(`=SUMIF(A${bStart}:A${bEnd},"Ruchi",D${bStart}:D${bEnd})`);
  sav.getRange(r, 4).setFormula(`=B${r}+C${r}`);
}

function jsonOut(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

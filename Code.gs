/**
 * JAYA PARAMESWAR TRADERS (V5.1) - PRODUCTION REAL-TIME GOOGLE SHEETS SYNC BACKEND
 * Deploy: Extensions -> Apps Script -> Deploy -> New deployment -> Web app
 * Execute as: Me | Who has access: Anyone
 * Optional Security: Set APP_PIN (e.g. "4829") below and enter the same PIN in App -> Sync.
 */

const APP_PIN = ""; // Leave "" for open access, or set a secret PIN like "4829"
const MAX_DATA_ROW = 2004;

const SHEET_MAP = {
  raw_trade: "1_Raw_Trade",
  processing: "2_Processing",
  grade_output: "3_Grade_Output",
  kernel_sales: "4_Kernel_Sales",
  expenses: "5_Expenses",
  cash_bank: "6_Cash_Bank",
  parties: "Parties"
};

function fmtDate(val) {
  if (!val) return "";
  if (val instanceof Date) return Utilities.formatDate(val, Session.getScriptTimeZone(), "yyyy-MM-dd");
  return String(val).slice(0, 10);
}

function checkPin(pin) {
  if (!APP_PIN) return true;
  return String(pin || "") === String(APP_PIN);
}

function findFirstEmptyRow(sh) {
  const maxCheck = Math.min(MAX_DATA_ROW, Math.max(sh.getLastRow() + 1, 5));
  if (maxCheck < 5) return 5;
  const colA = sh.getRange(5, 1, maxCheck - 4, 1).getValues();
  for (let i = 0; i < colA.length; i++) {
    if (colA[i][0] === "" || colA[i][0] === null) return i + 5;
  }
  return maxCheck + 1;
}

function findRowById(sh, table, id) {
  const last = Math.min(MAX_DATA_ROW, sh.getLastRow());
  if (last < 5) return -1;
  const vals = sh.getRange(5, 1, last - 4, 3).getValues();
  for (let i = 0; i < vals.length; i++) {
    if (!vals[i][0]) continue;
    if (table === "grade_output") {
      const comp = String(vals[i][0]) + "_" + String(vals[i][2]) + "_" + fmtDate(vals[i][1]);
      if (comp === id) return i + 5;
    } else if (String(vals[i][0]) === String(id)) {
      return i + 5;
    }
  }
  return -1;
}

function doGet(e) {
  try {
    const pin = (e && e.parameter) ? e.parameter.pin : "";
    if (!checkPin(pin)) return jsonOut({ ok: false, error: "Invalid APP_PIN" });

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const action = (e && e.parameter && e.parameter.action) ? e.parameter.action : "sync";
    if (action === "ping") {
      return jsonOut({ ok: true, sheet: ss.getName(), version: "5.1.0", brand: "Jaya Parameswar Traders", ts: new Date().toISOString() });
    }

    const sum = ss.getSheetByName("Summary");
    const openings = sum ? {
      report_date: fmtDate(sum.getRange("B3").getValue()),
      open_rcn_kg: Number(sum.getRange("D3").getValue() || 0),
      open_rcn_val: Number(sum.getRange("F3").getValue() || 0),
      open_cash: Number(sum.getRange("H3").getValue() || 0),
      open_bank: Number(sum.getRange("B4").getValue() || 0),
      open_cust_due: Number(sum.getRange("D4").getValue() || 0),
      open_supp_due: Number(sum.getRange("F4").getValue() || 0)
    } : {};

    const readTable = (shName, cols, mapper) => {
      const sh = ss.getSheetByName(shName);
      if (!sh) return [];
      const last = Math.min(MAX_DATA_ROW, sh.getLastRow());
      if (last < 5) return [];
      const vals = sh.getRange(5, 1, last - 4, cols).getValues();
      const out = [];
      for (let i = 0; i < vals.length; i++) {
        if (!vals[i][0]) continue;
        out.push(mapper(vals[i]));
      }
      return out;
    };

    const data = {
      raw_trade: readTable("1_Raw_Trade", 12, r => ({
        id: String(r[0]), date: fmtDate(r[1]), party: String(r[2]), type: String(r[3]),
        qty: Number(r[4]||0), rate: Number(r[5]||0), amount: Number(r[6]||0),
        mode: String(r[7]||"Cash"), due_date: fmtDate(r[8])
      })),
      processing: readTable("2_Processing", 12, r => ({
        id: String(r[0]), date: fmtDate(r[1]), shift: String(r[2]),
        rcn_used: Number(r[3]||0), kernel_out: Number(r[4]||0),
        proc_cost: Number(r[5]||0), mode: String(r[6]||"Credit")
      })),
      grade_output: readTable("3_Grade_Output", 6, r => ({
        id: String(r[0]) + "_" + String(r[2]) + "_" + fmtDate(r[1]),
        batch_id: String(r[0]), date: fmtDate(r[1]), grade: String(r[2]),
        qty: Number(r[3]||0), shift: String(r[4]||""), remarks: String(r[5]||"")
      })),
      kernel_sales: readTable("4_Kernel_Sales", 12, r => ({
        id: String(r[0]), date: fmtDate(r[1]), customer: String(r[2]), grade: String(r[3]),
        qty: Number(r[4]||0), rate: Number(r[5]||0), amount: Number(r[6]||0),
        mode: String(r[7]||"Cash"), due_date: fmtDate(r[8])
      })),
      expenses: readTable("5_Expenses", 10, r => ({
        id: String(r[0]), date: fmtDate(r[1]), head: String(r[2]), details: String(r[3]||""),
        amount: Number(r[4]||0), mode: String(r[5]||"Cash"), due_date: fmtDate(r[6])
      })),
      cash_bank: readTable("6_Cash_Bank", 8, r => ({
        id: String(r[0]), date: fmtDate(r[1]), party: String(r[2]), type: String(r[3]),
        mode: String(r[4]||"Bank"), amount: Number(r[5]||0), ref_id: String(r[6]||""), notes: String(r[7]||"")
      })),
      parties: readTable("Parties", 7, r => ({
        id: String(r[0]), name: String(r[0]), type: String(r[1]||"Customer"),
        phone: String(r[2]||""), place: String(r[3]||""), notes: String(r[4]||"")
      }))
    };

    return jsonOut({ ok: true, openings: openings, data: data, ts: new Date().toISOString() });
  } catch (err) {
    return jsonOut({ ok: false, error: String(err) });
  }
}

function buildRow(table, row, rIdx) {
  const M = MAX_DATA_ROW;
  if (table === "raw_trade") {
    return [
      row.id, row.date, row.party, row.type, Number(row.qty), Number(row.rate),
      `=IF(AND(ISNUMBER(E${rIdx}),ISNUMBER(F${rIdx})),E${rIdx}*F${rIdx},"")`,
      row.mode, row.due_date || "",
      `=IF(A${rIdx}="","",IF(H${rIdx}<>"Credit",G${rIdx},SUMIFS('6_Cash_Bank'!$F$5:$F$${M},'6_Cash_Bank'!$G$5:$G$${M},A${rIdx},'6_Cash_Bank'!$B$5:$B$${M},"<="&Summary!$B$3)))`,
      `=IF(A${rIdx}="","",MAX(0,G${rIdx}-J${rIdx}))`,
      `=IF(A${rIdx}="","",IF(K${rIdx}<=0.01,"Paid",IF(AND(ISNUMBER(I${rIdx}),I${rIdx}<Summary!$B$3),"Overdue","Pending")))`
    ];
  }
  if (table === "processing") {
    return [
      row.id, row.date, row.shift, Number(row.rcn_used), Number(row.kernel_out),
      Number(row.proc_cost), row.mode,
      `=IF(AND(ISNUMBER(D${rIdx}),D${rIdx}>0),E${rIdx}/D${rIdx},"")`,
      `=IF(A${rIdx}="","",IF(OR(H${rIdx}<0.15,H${rIdx}>0.35),"Check Yield","OK"))`,
      `=IF(A${rIdx}="","",IF(G${rIdx}<>"Credit",F${rIdx},SUMIFS('6_Cash_Bank'!$F$5:$F$${M},'6_Cash_Bank'!$G$5:$G$${M},A${rIdx},'6_Cash_Bank'!$B$5:$B$${M},"<="&Summary!$B$3)))`,
      `=IF(A${rIdx}="","",MAX(0,F${rIdx}-J${rIdx}))`,
      `=IF(A${rIdx}="","",IF(K${rIdx}<=0.01,"Paid","Pending"))`
    ];
  }
  if (table === "grade_output") {
    return [row.batch_id, row.date, row.grade, Number(row.qty), row.shift || "", row.remarks || ""];
  }
  if (table === "kernel_sales") {
    return [
      row.id, row.date, row.customer, row.grade, Number(row.qty), Number(row.rate),
      `=IF(AND(ISNUMBER(E${rIdx}),ISNUMBER(F${rIdx})),E${rIdx}*F${rIdx},"")`,
      row.mode, row.due_date || "",
      `=IF(A${rIdx}="","",IF(H${rIdx}<>"Credit",G${rIdx},SUMIFS('6_Cash_Bank'!$F$5:$F$${M},'6_Cash_Bank'!$G$5:$G$${M},A${rIdx},'6_Cash_Bank'!$B$5:$B$${M},"<="&Summary!$B$3)))`,
      `=IF(A${rIdx}="","",MAX(0,G${rIdx}-J${rIdx}))`,
      `=IF(A${rIdx}="","",IF(K${rIdx}<=0.01,"Paid",IF(AND(ISNUMBER(I${rIdx}),I${rIdx}<Summary!$B$3),"Overdue","Pending")))`
    ];
  }
  if (table === "expenses") {
    return [
      row.id, row.date, row.head, row.details || "", Number(row.amount), row.mode, row.due_date || "",
      `=IF(A${rIdx}="","",IF(F${rIdx}<>"Credit",E${rIdx},SUMIFS('6_Cash_Bank'!$F$5:$F$${M},'6_Cash_Bank'!$G$5:$G$${M},A${rIdx},'6_Cash_Bank'!$B$5:$B$${M},"<="&Summary!$B$3)))`,
      `=IF(A${rIdx}="","",MAX(0,E${rIdx}-H${rIdx}))`,
      `=IF(A${rIdx}="","",IF(I${rIdx}<=0.01,"Paid",IF(AND(ISNUMBER(G${rIdx}),G${rIdx}<Summary!$B$3),"Overdue","Pending")))`
    ];
  }
  if (table === "cash_bank") {
    return [row.id, row.date, row.party, row.type, row.mode, Number(row.amount), row.ref_id || "", row.notes || ""];
  }
  if (table === "parties") {
    return [
      row.name, row.type, row.phone || "", row.place || "", row.notes || "",
      `=IF(A${rIdx}="","",SUMIF('4_Kernel_Sales'!$C$5:$C$${M},A${rIdx},'4_Kernel_Sales'!$K$5:$K$${M})+SUMIFS('1_Raw_Trade'!$K$5:$K$${M},'1_Raw_Trade'!$C$5:$C$${M},A${rIdx},'1_Raw_Trade'!$D$5:$D$${M},"Raw Sale"))`,
      `=IF(A${rIdx}="","",SUMIFS('1_Raw_Trade'!$K$5:$K$${M},'1_Raw_Trade'!$C$5:$C$${M},A${rIdx},'1_Raw_Trade'!$D$5:$D$${M},"Purchase"))`
    ];
  }
  return null;
}

function clearInputCols(sh, table, rIdx) {
  // Clears only data-entry columns so pre-filled formula columns & $5:$2004 ranges stay 100% intact
  const clearMap = {
    raw_trade: [1,2,3,4,5,6,8,9],
    processing: [1,2,3,4,5,6,7],
    grade_output: [1,2,3,4,5,6],
    kernel_sales: [1,2,3,4,5,6,8,9],
    expenses: [1,2,3,4,5,6,7],
    cash_bank: [1,2,3,4,5,6,7,8],
    parties: [1,2,3,4,5]
  };
  const cols = clearMap[table] || [1];
  cols.forEach(c => sh.getRange(rIdx, c).clearContent());
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return jsonOut({ ok: false, error: "Server busy — please retry" });
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const payload = JSON.parse(e.postData.contents);
    if (!checkPin(payload.pin)) return jsonOut({ ok: false, error: "Invalid APP_PIN" });

    const action = payload.action || "add";
    if (action === "openings") {
      const sum = ss.getSheetByName("Summary");
      const o = payload.openings;
      if (sum && o) {
        if (o.open_rcn_kg !== undefined) sum.getRange("D3").setValue(Number(o.open_rcn_kg));
        if (o.open_rcn_val !== undefined) sum.getRange("F3").setValue(Number(o.open_rcn_val));
        if (o.open_cash !== undefined) sum.getRange("H3").setValue(Number(o.open_cash));
        if (o.open_bank !== undefined) sum.getRange("B4").setValue(Number(o.open_bank));
        if (o.open_cust_due !== undefined) sum.getRange("D4").setValue(Number(o.open_cust_due));
        if (o.open_supp_due !== undefined) sum.getRange("F4").setValue(Number(o.open_supp_due));
      }
      return jsonOut({ ok: true, action: "openings" });
    }

    const table = payload.table;
    const shName = SHEET_MAP[table];
    if (!shName) return jsonOut({ ok: false, error: "Invalid table: " + table });
    const sh = ss.getSheetByName(shName);

    if (action === "delete") {
      const rIdx = findRowById(sh, table, payload.id);
      if (rIdx > 0) clearInputCols(sh, table, rIdx);
      return jsonOut({ ok: true, action: "delete", deleted: rIdx > 0 });
    }

    const row = payload.row;
    const keyId = table === "parties" ? row.name : row.id;
    let rIdx = findRowById(sh, table, keyId);
    if (rIdx < 0) rIdx = findFirstEmptyRow(sh);
    if (rIdx > MAX_DATA_ROW) return jsonOut({ ok: false, error: "Tab capacity (2,000 rows) reached — archive year" });

    const arr = buildRow(table, row, rIdx);
    sh.getRange(rIdx, 1, 1, arr.length).setValues([arr]);
    return jsonOut({ ok: true, action: action, row: rIdx, id: keyId });
  } catch (err) {
    return jsonOut({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function jsonOut(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

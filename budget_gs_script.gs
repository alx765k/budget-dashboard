/**
 * 🏦 Budget Dashboard — Google Apps Script Backend
 *
 * Deploy this script as a Web App linked to your Google Sheet.
 * It provides a REST API that the HTML dashboard calls to read/write data.
 *
 * DEPLOYMENT INSTRUCTIONS:
 * 1. Open https://script.google.com/
 * 2. Create a new project, paste this entire file
 * 3. Save (Ctrl+S), name it "Budget Dashboard API"
 * 4. Run → "doGet" → Review permissions (first time)
 * 5. Deploy → New deployment → Type: Web app
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 6. Copy the Web App URL — you'll paste it into the dashboard HTML
 *
 * SPREADSHEET STRUCTURE (auto-created on first run):
 *   Transactions: Date | Description | Category | Amount | Type | ID
 *   Debts:        Name | Balance | APR | Min Payment | Extra/Month | ID
 *   Income:       Source | Amount | Frequency | ID
 */

// ── CONFIG ──────────────────────────────────────────────────────────────────
const SHEET_NAME = 'Budget Dashboard';

// Set this to your deployed Web App URL after first deploy
// (or the dashboard will auto-detect from where it's being served)
const SCRIPT_URL = ScriptApp.getService().getUrl();

// ── SHEET INIT ──────────────────────────────────────────────────────────────
function getOrCreateSheet(name, headers) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.appendRow(headers);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#1a1d28').setFontColor('#e4e6f0');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function ensureSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.setName(SHEET_NAME);
  
  getOrCreateSheet('Transactions', ['Date', 'Description', 'Category', 'Amount', 'Type', 'ID']);
  getOrCreateSheet('Debts', ['Name', 'Balance', 'APR', 'Min Payment', 'Extra/Month', 'ID']);
  getOrCreateSheet('Income', ['Source', 'Amount', 'Frequency', 'ID']);
  
  // Ensure ID columns auto-increment
  ['Transactions', 'Debts', 'Income'].forEach(name => {
    const sheet = ss.getSheetByName(name);
    const data = sheet.getDataRange().getValues();
    if (data.length <= 1) {
      sheet.getRange(2, data[0].length).setValue(1);
    }
  });
}

function getNextId(sheet) {
  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) return 1;
  let maxId = 0;
  const idCol = data[0].length - 1; // last column
  for (let i = 1; i < data.length; i++) {
    if (data[i][idCol] > maxId) maxId = data[i][idCol];
  }
  return maxId + 1;
}

// ── CORS ────────────────────────────────────────────────────────────────────
function sendJson(data, status = 200) {
  const output = ContentService.createTextOutput(JSON.stringify(data));
  output.setMimeType(ContentService.MimeType.JSON);
  // CORS headers for cross-origin requests from the dashboard
  return output;
}

// ── API: STATS ──────────────────────────────────────────────────────────────
function getStats() {
  ensureSheets();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // Transactions
  const txSheet = ss.getSheetByName('Transactions');
  const txData = txSheet ? txSheet.getDataRange().getValues().slice(1) : [];
  const transactions = txData.filter(r => r[0] && r[1]).map(r => ({
    date: r[0], desc: r[1], cat: r[2], amount: Number(r[3]) || 0,
    type: r[4], id: Number(r[5]) || 0
  }));
  
  // Current month
  const now = new Date();
  const monthStr = `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}`;
  const monthTxs = transactions.filter(t => t.date && t.date.toString().startsWith(monthStr));
  
  const monthIncome = monthTxs.filter(t => t.type === 'income').reduce((s, t) => s + t.amount, 0);
  const monthExpenses = monthTxs.filter(t => t.type === 'expense').reduce((s, t) => s + t.amount, 0);
  
  // Monthly breakdown (last 12 months)
  const monthly = [];
  for (let i = 11; i >= 0; i--) {
    const d = new Date(now.getFullYear(), now.getMonth() - i, 1);
    const m = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}`;
    const mTxs = transactions.filter(t => t.date && t.date.toString().startsWith(m));
    monthly.push({
      month: m,
      income: mTxs.filter(t => t.type === 'income').reduce((s, t) => s + t.amount, 0),
      expenses: mTxs.filter(t => t.type === 'expense').reduce((s, t) => s + t.amount, 0)
    });
  }
  
  // Category breakdown (current month)
  const categories = {};
  monthTxs.filter(t => t.type === 'expense').forEach(t => {
    categories[t.cat || 'Other'] = (categories[t.cat || 'Other'] || 0) + t.amount;
  });
  const categoryList = Object.entries(categories).map(([k, v]) => ({ category: k, total: Math.round(v * 100) / 100 }));
  
  // Totals
  const totalIncome = transactions.filter(t => t.type === 'income').reduce((s, t) => s + t.amount, 0);
  const totalExpenses = transactions.filter(t => t.type === 'expense').reduce((s, t) => s + t.amount, 0);
  
  // Debts
  const debtSheet = ss.getSheetByName('Debts');
  const debtData = debtSheet ? debtSheet.getDataRange().getValues().slice(1) : [];
  const debtTotal = debtData.filter(r => r[0]).reduce((s, r) => s + (Number(r[1]) || 0), 0);
  const debtCount = debtData.filter(r => r[0]).length;
  
  // Income sources
  const incSheet = ss.getSheetByName('Income');
  const incData = incSheet ? incSheet.getDataRange().getValues().slice(1) : [];
  const FREQ_MULT = { weekly: 4.33, biweekly: 2.17, monthly: 1, annual: 1/12 };
  const monthlyIncome = incData.filter(r => r[0]).reduce((s, r) => {
    return s + (Number(r[1]) || 0) * (FREQ_MULT[r[2]] || 1);
  }, 0);
  
  return {
    monthly,
    categories: categoryList,
    totals: {
      total_income: Math.round(totalIncome * 100) / 100,
      total_expenses: Math.round(totalExpenses * 100) / 100,
      net_savings: Math.round((totalIncome - totalExpenses) * 100) / 100,
      this_month_income: Math.round(monthIncome * 100) / 100,
      this_month_expenses: Math.round(monthExpenses * 100) / 100,
      this_month_net: Math.round((monthIncome - monthExpenses) * 100) / 100,
    },
    debts: { total: Math.round(debtTotal * 100) / 100, count: debtCount },
    monthly_income: Math.round(monthlyIncome * 100) / 100,
    transactions,
  };
}

// ── API: TRANSACTIONS ───────────────────────────────────────────────────────
function getTransactions() {
  ensureSheets();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Transactions');
  const data = sheet ? sheet.getDataRange().getValues().slice(1) : [];
  return data.filter(r => r[0] && r[1]).map(r => ({
    id: Number(r[5]) || 0, date: r[0], desc: r[1], cat: r[2],
    amount: Number(r[3]) || 0, type: r[4]
  }));
}

function addTransaction(body) {
  ensureSheets();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Transactions');
  const id = getNextId(sheet);
  sheet.appendRow([body.date, body.description, body.category || 'Other', Number(body.amount), body.type, id]);
  return { ok: true, id };
}

function deleteTransaction(id) {
  ensureSheets();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Transactions');
  const data = sheet.getDataRange().getValues();
  for (let i = data.length - 1; i >= 1; i--) {
    if (Number(data[i][5]) === Number(id)) {
      sheet.deleteRow(i + 1);
      return { ok: true };
    }
  }
  return { ok: false, error: 'Not found' };
}

// ── API: DEBTS ──────────────────────────────────────────────────────────────
function getDebts() {
  ensureSheets();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Debts');
  const data = sheet ? sheet.getDataRange().getValues().slice(1) : [];
  return data.filter(r => r[0]).map(r => ({
    id: Number(r[5]) || 0, name: r[0], balance: Number(r[1]) || 0,
    rate: Number(r[2]) || 0, minPmt: Number(r[3]) || 0, extra: Number(r[4]) || 0
  }));
}

function addDebt(body) {
  ensureSheets();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Debts');
  const id = getNextId(sheet);
  sheet.appendRow([body.name, Number(body.balance), Number(body.interest_rate),
    Number(body.min_payment), Number(body.extra_payment || 0), id]);
  return { ok: true, id };
}

function deleteDebt(id) {
  ensureSheets();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Debts');
  const data = sheet.getDataRange().getValues();
  for (let i = data.length - 1; i >= 1; i--) {
    if (Number(data[i][5]) === Number(id)) {
      sheet.deleteRow(i + 1);
      return { ok: true };
    }
  }
  return { ok: false, error: 'Not found' };
}

// ── API: INCOME ─────────────────────────────────────────────────────────────
function getIncome() {
  ensureSheets();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Income');
  const data = sheet ? sheet.getDataRange().getValues().slice(1) : [];
  return data.filter(r => r[0]).map(r => ({
    id: Number(r[3]) || 0, source: r[0], amount: Number(r[1]) || 0, freq: r[2]
  }));
}

function addIncome(body) {
  ensureSheets();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Income');
  const id = getNextId(sheet);
  sheet.appendRow([body.source, Number(body.amount), body.frequency, id]);
  return { ok: true, id };
}

function deleteIncome(id) {
  ensureSheets();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Income');
  const data = sheet.getDataRange().getValues();
  for (let i = data.length - 1; i >= 1; i--) {
    if (Number(data[i][3]) === Number(id)) {
      sheet.deleteRow(i + 1);
      return { ok: true };
    }
  }
  return { ok: false, error: 'Not found' };
}

// ── API: DEBT PAYOFF CALCULATOR ─────────────────────────────────────────────
function calcPayoff(params) {
  const strategy = params.strategy || 'snowball';
  const extra = Number(params.extra) || 0;
  const debts = getDebts();
  
  if (!debts.length) return { schedule: [], total_interest: 0, months_to_clear: 0, total_paid: 0 };
  
  let active = debts.map(d => ({
    name: d.name, balance: d.balance, apr: d.rate,
    rate: d.rate / 100 / 12, minPmt: d.minPmt, extra: d.extra || 0,
    origBal: d.balance
  }));
  
  if (strategy === 'snowball') active.sort((a, b) => (a.balance - b.balance) || (b.rate - a.rate));
  else active.sort((a, b) => (b.rate - a.rate) || (a.balance - b.balance));
  
  const schedule = [];
  let totalInterest = 0, totalPrincipal = active.reduce((s, d) => s + d.balance, 0);
  let month = 0;
  
  while (active.some(d => d.balance > 0.01) && month < 600) {
    month++;
    const entry = { month, payments: [], totalBalance: 0 };
    const freedUp = active.filter(d => d.balance <= 0.01).reduce((s, d) => s + d.minPmt, 0);
    let extraThis = extra + freedUp;
    
    for (let i = 0; i < active.length; i++) {
      const d = active[i];
      if (d.balance <= 0.01) {
        entry.payments.push({ name: d.name, pmt: 0, int: 0, prin: 0, rem: 0 });
        continue;
      }
      const interest = d.balance * d.rate;
      totalInterest += interest;
      let payment = Math.min(d.minPmt, d.balance + interest);
      if (i === 0 && extraThis > 0) {
        payment = Math.min(payment + extraThis, d.balance + interest);
        extraThis = 0;
      }
      const prinPaid = payment - interest;
      d.balance -= prinPaid;
      if (d.balance < 0) d.balance = 0;
      entry.payments.push({
        name: d.name, pmt: Math.round(payment * 100) / 100,
        int: Math.round(interest * 100) / 100,
        prin: Math.round(prinPaid * 100) / 100,
        rem: Math.round(d.balance * 100) / 100
      });
    }
    entry.totalBalance = Math.round(active.reduce((s, d) => s + d.balance, 0) * 100) / 100;
    schedule.push(entry);
  }
  
  totalInterest = Math.round(totalInterest * 100) / 100;
  
  return {
    schedule: schedule.slice(0, 120), // first 120 months
    total_interest: totalInterest,
    months_to_clear: schedule.length,
    total_paid: Math.round((totalPrincipal + totalInterest) * 100) / 100,
    total_principal: Math.round(totalPrincipal * 100) / 100,
    strategy,
  };
}

// ── ROUTER ───────────────────────────────────────────────────────────────────
function doGet(e) {
  const params = e.parameter || {};
  const action = params.action || 'stats';
  
  try {
    let result;
    switch (action) {
      case 'stats': result = getStats(); break;
      case 'transactions': result = getTransactions(); break;
      case 'debts': result = getDebts(); break;
      case 'income': result = getIncome(); break;
      case 'payoff': result = calcPayoff(params); break;
      default: result = { error: 'Unknown action: ' + action };
    }
    return sendJson(result);
  } catch (err) {
    return sendJson({ error: err.toString() }, 500);
  }
}

function doPost(e) {
  const params = e.parameter || {};
  const action = params.action || '';
  
  // Parse POST body
  let body = {};
  try {
    if (e.postData && e.postData.contents) {
      body = JSON.parse(e.postData.contents);
    }
  } catch (err) { /* use params */ }
  
  // Merge query params as fallback
  Object.keys(params).forEach(k => { if (!body[k]) body[k] = params[k]; });
  
  try {
    let result;
    switch (action) {
      case 'addTransaction': result = addTransaction(body); break;
      case 'deleteTransaction': result = deleteTransaction(body.id || params.id); break;
      case 'addDebt': result = addDebt(body); break;
      case 'deleteDebt': result = deleteDebt(body.id || params.id); break;
      case 'addIncome': result = addIncome(body); break;
      case 'deleteIncome': result = deleteIncome(body.id || params.id); break;
      default: result = { error: 'Unknown action: ' + action };
    }
    return sendJson(result);
  } catch (err) {
    return sendJson({ error: err.toString() }, 500);
  }
}

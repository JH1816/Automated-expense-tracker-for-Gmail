// ============================================================
// EXPENSE & INCOME TRACKER — Google Apps Script
// ============================================================

const SHEET_NAME = 'Transactions';
const DASHBOARD_SHEET = 'Dashboard';
const CATEGORIES = ['Food','Transport','Utilities','Travel','Entertainment','Family','Shopping','Groceries','Allowance','Gifts','Healthcare','Subscriptions','Investments','Tuition','Paycheck','Other'];
const GMAIL_LABEL = 'ExpenseTracker';

// ── Setup ───────────────────────────────────────────────────

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('💰 Tracker')
    .addItem('Open Dashboard', 'openDashboard')
    .addItem('Add Entry', 'showAddEntry')
    .addSeparator()
    .addItem('Scan Gmail Now', 'scanGmailNow')
    .addItem('Setup Gmail Trigger', 'setupGmailTrigger')
    .addSeparator()
    .addItem('Refresh Dashboard', 'refreshDashboard')
    .addToUi();
}

function setupSpreadsheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let txSheet = ss.getSheetByName(SHEET_NAME);
  if (!txSheet) {
    txSheet = ss.insertSheet(SHEET_NAME);
  }
  txSheet.clearFormats();

  const headers = ['Date', 'Note', 'Amount (SGD)', 'Category', 'Type', 'Source'];
  txSheet.getRange(1, 1, 1, headers.length).setValues([headers]);

  const headerRange = txSheet.getRange(1, 1, 1, headers.length);
  headerRange.setBackground('#1a1a2e');
  headerRange.setFontColor('#e0e0e0');
  headerRange.setFontWeight('bold');
  headerRange.setFontSize(11);

  txSheet.setColumnWidth(1, 160);
  txSheet.setColumnWidth(2, 220);
  txSheet.setColumnWidth(3, 130);
  txSheet.setColumnWidth(4, 130);
  txSheet.setColumnWidth(5, 100);
  txSheet.setColumnWidth(6, 110);
  txSheet.setFrozenRows(1);

  let dashSheet = ss.getSheetByName(DASHBOARD_SHEET);
  if (!dashSheet) {
    dashSheet = ss.insertSheet(DASHBOARD_SHEET, 0);
  }

  ss.setActiveSheet(dashSheet);
  Logger.log('Setup complete.');
}

// ── Add / Edit / Delete Entries ──────────────────────────────

function showAddEntry() {
  const html = HtmlService.createHtmlOutputFromFile('AddEntry')
    .setWidth(440)
    .setHeight(480)
    .setTitle('Add Transaction');
  SpreadsheetApp.getUi().showModalDialog(html, 'Add Transaction');
}

function addEntry(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let txSheet = ss.getSheetByName(SHEET_NAME);
  if (!txSheet) { setupSpreadsheet(); txSheet = ss.getSheetByName(SHEET_NAME); }

  const row = [
    data.date,
    data.note,
    parseFloat(data.amount),
    data.category,
    data.type,
    'Manual'
  ];
  txSheet.appendRow(row);
  applyRowFormatting(txSheet, txSheet.getLastRow(), data.type);
  refreshDashboard();
  return { success: true };
}

// NEW: Update an existing entry by row index (1-based, matches getTransactions output)
function updateEntry(rowIndex, data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) throw new Error('Transactions sheet not found');

  // rowIndex from getTransactions is the index in the data array (1-based excluding header).
  // The actual sheet row is rowIndex + 1.
  const actualRow = rowIndex + 1;

  // Read the existing row to preserve the Source column (col 6)
  const existing = sheet.getRange(actualRow, 1, 1, 6).getValues()[0];
  const source = existing[5] || 'Manual';

  const newRow = [
    data.date,
    data.note,
    parseFloat(data.amount),
    data.category,
    data.type,
    source
  ];
  sheet.getRange(actualRow, 1, 1, 6).setValues([newRow]);
  applyRowFormatting(sheet, actualRow, data.type);
  refreshDashboard();
  return { success: true };
}

function deleteEntry(rowIndex) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAME);
  sheet.deleteRow(rowIndex + 1);
  refreshDashboard();
  return { success: true };
}

function applyRowFormatting(sheet, rowNum, type) {
  const range = sheet.getRange(rowNum, 1, 1, 6);
  if (type === 'Income') {
    range.setBackground('#e8f5e9');
    sheet.getRange(rowNum, 3).setFontColor('#2e7d32').setFontWeight('bold');
  } else {
    const bg = rowNum % 2 === 0 ? '#f9f9f9' : '#ffffff';
    range.setBackground(bg);
    sheet.getRange(rowNum, 3).setFontColor('#c62828').setFontWeight('bold');
  }
}

// ── Gmail Integration ────────────────────────────────────────

function setupGmailTrigger() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'scanGmailNow') {
      ScriptApp.deleteTrigger(t);
    }
  });

  ScriptApp.newTrigger('scanGmailNow')
    .timeBased()
    .everyHours(1)
    .create();

  try {
    GmailApp.createLabel(GMAIL_LABEL);
  } catch(e) { /* label already exists */ }

  SpreadsheetApp.getUi().alert('✅ Gmail trigger set up! Inbox will be scanned every 1 hours.\n\nEmails that are processed will be labeled "' + GMAIL_LABEL + '".');
}

function scanGmailNow() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) { setupSpreadsheet(); sheet = ss.getSheetByName(SHEET_NAME); }

  const queries = [
    'from:ibanking.alert@dbs.com subject:"iBanking Alerts" newer_than:7d',
    'subject:(receipt OR payment OR purchase OR transaction OR order OR invoice OR charged) -category:promotions is:unread newer_than:7d',
    'from:(receipts OR billing OR payments OR invoices) -category:promotions is:unread newer_than:7d'
  ];

  const processedIds = getProcessedEmailIds();
  let newEntries = 0;

  for (const query of queries) {
    const threads = GmailApp.search(query, 0, 20);
    for (const thread of threads) {
      const messages = thread.getMessages();
      for (const msg of messages) {
        const msgId = msg.getId();
        if (processedIds.has(msgId)) continue;

        const parsed = parseEmailTransaction(msg);
        if (parsed) {
          sheet.appendRow([
            parsed.date,
            parsed.note,
            parsed.amount,
            parsed.category,
            'Expense',
            'Gmail'
          ]);
          applyRowFormatting(sheet, sheet.getLastRow(), 'Expense');
          newEntries++;
        }

        markEmailProcessed(msgId);
      }

      try {
        const label = GmailApp.getUserLabelByName(GMAIL_LABEL) || GmailApp.createLabel(GMAIL_LABEL);
        thread.addLabel(label);
      } catch(e) {}
    }
  }

  if (newEntries > 0) {
    refreshDashboard();
    Logger.log(newEntries + ' new transactions imported from Gmail.');
  }
  return newEntries;
}

function parseEmailTransaction(msg) {
  const subject = msg.getSubject() || '';
  const body = msg.getPlainBody() || '';
  const htmlBody = msg.getBody() || '';
  const fullText = subject + '\n' + body + '\n' + htmlBody;

  const promoKeywords = /still thinking about|win|missed this|drop|congratulate|prep|signatures|% off|discount|sale|special offer/i;
  if (promoKeywords.test(subject)) return null;

  if (/manage alert|request.*completed|has been completed.*request/i.test(body)) return null;

  const date = Utilities.formatDate(msg.getDate(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');

  const amountPatterns = [
    /(?:SGD|S\$|\$|USD)\s*([0-9,]+\.[0-9]{2})/i,
    /(?:total|amount|charged|paid|cost)[^\d]*([0-9,]+\.[0-9]{2})/i,
    /([0-9,]+\.[0-9]{2})\s*(?:SGD|USD)/i
  ];

  let amount = null;
  for (const pattern of amountPatterns) {
    const match = fullText.match(pattern);
    if (match) {
      amount = parseFloat(match[1].replace(/,/g, ''));
      if (amount > 0 && amount < 100000) break;
    }
  }
  if (!amount) return null;

  let note = subject;
  const toMatch = htmlBody.match(/\>To:\<\/td\>\s*\<td[^>]*\>([^<]+)\</i) ||
                  body.match(/To:\s*([^\n\r]+)/i);
  if (toMatch) {
    let merchant = toMatch[1].trim();
    merchant = merchant.replace(/\s*\((?:UEN|A\/C)[^)]*\)/gi, '').replace(/PTE\.?\s*LTD\.?/gi, '').trim();
    if (merchant.length > 2 && merchant.length < 60) note = merchant;
  }
  if (note.length > 80) note = note.substring(0, 80);

  const category = guessCategory(fullText + ' ' + note);
  return { date, note, amount, category };
}

function guessCategory(text) {
  const t = text.toLowerCase();
  if (/grab|uber|taxi|mrt|bus|transit|transport|ez-link|gojek|lyft|commute/.test(t)) return 'Transport';
  if (/netflix|spotify|disney|apple.*subscription|hulu|prime.*video|subscription/.test(t)) return 'Subscriptions';
  if (/hospital|clinic|pharmacy|medical|health|dental|doctor/.test(t)) return 'Healthcare';
  if (/restaurant|cafe|food|delivery|foodpanda|deliveroo|mcdonalds|kfc|starbucks|hawker|kopitiam|koi/.test(t)) return 'Food';
  if (/fairprice|cold storage|giant|sheng siong|supermarket|grocery/.test(t)) return 'Groceries';
  if (/lazada|shopee|amazon|zalora|shop|store|purchase|order confirm/.test(t)) return 'Shopping';
  if (/spgroup|electric|water|gas|power|utility|utilities/.test(t)) return 'Utilities';
  if (/flight|hotel|airbnb|agoda|booking\.com|expedia|travel|holiday/.test(t)) return 'Travel';
  if (/cinema|movie|concert|entertainment|ticket/.test(t)) return 'Entertainment';
  return 'Other';
}

function getProcessedEmailIds() {
  const props = PropertiesService.getScriptProperties();
  const raw = props.getProperty('processedEmails') || '[]';
  return new Set(JSON.parse(raw));
}

function markEmailProcessed(id) {
  const props = PropertiesService.getScriptProperties();
  const ids = JSON.parse(props.getProperty('processedEmails') || '[]');
  ids.push(id);
  if (ids.length > 500) ids.splice(0, ids.length - 500);
  props.setProperty('processedEmails', JSON.stringify(ids));
}

// ── Dashboard ────────────────────────────────────────────────

function openDashboard() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const dash = ss.getSheetByName(DASHBOARD_SHEET);
  if (dash) ss.setActiveSheet(dash);
  refreshDashboard();
}

function refreshDashboard() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let dash = ss.getSheetByName(DASHBOARD_SHEET);
  if (!dash) { dash = ss.insertSheet(DASHBOARD_SHEET, 0); }
  dash.clear();
  dash.clearFormats();

  const txSheet = ss.getSheetByName(SHEET_NAME);
  if (!txSheet || txSheet.getLastRow() < 2) {
    dash.getRange('A1').setValue('No transaction data yet. Add entries or scan Gmail.');
    return;
  }

  const data = txSheet.getRange(2, 1, txSheet.getLastRow() - 1, 6).getValues();
  const now = new Date();
  const thisMonth = now.getMonth();
  const thisYear = now.getFullYear();

  let totalIncome = 0, totalExpense = 0, monthIncome = 0, monthExpense = 0;
  const catTotals = {};
  const monthlyData = {};

  data.forEach(row => {
    const [dateRaw, note, amount, category, type] = row;
    if (!amount || !type) return;
    const d = new Date(dateRaw);
    const isThisMonth = (d.getMonth() === thisMonth && d.getFullYear() === thisYear);
    const monthKey = Utilities.formatDate(d, Session.getScriptTimeZone(), 'MMM yyyy');

    if (type === 'Income') {
      totalIncome += amount;
      if (isThisMonth) monthIncome += amount;
    } else {
      totalExpense += amount;
      if (isThisMonth) {
        monthExpense += amount;
        catTotals[category] = (catTotals[category] || 0) + amount;
      }
    }

    if (!monthlyData[monthKey]) monthlyData[monthKey] = { income: 0, expense: 0 };
    if (type === 'Income') monthlyData[monthKey].income += amount;
    else monthlyData[monthKey].expense += amount;
  });

  dash.setColumnWidth(1, 30);
  dash.setColumnWidth(2, 160);
  dash.setColumnWidth(3, 140);
  dash.setColumnWidth(4, 140);
  dash.setColumnWidth(5, 140);
  dash.setColumnWidth(6, 30);
  dash.setColumnWidth(7, 160);
  dash.setColumnWidth(8, 140);
  dash.setColumnWidth(9, 110);
  dash.setColumnWidth(10, 110);

  const titleRange = dash.getRange('B1:H1');
  titleRange.merge();
  titleRange.setValue('💰 Expense & Income Dashboard');
  titleRange.setBackground('#1a1a2e');
  titleRange.setFontColor('#ffffff');
  titleRange.setFontSize(16);
  titleRange.setFontWeight('bold');
  titleRange.setHorizontalAlignment('center');
  titleRange.setVerticalAlignment('middle');
  dash.setRowHeight(1, 50);

  const subRange = dash.getRange('B2:H2');
  subRange.merge();
  subRange.setValue('Last updated: ' + Utilities.formatDate(now, Session.getScriptTimeZone(), 'dd MMM yyyy, HH:mm'));
  subRange.setBackground('#16213e');
  subRange.setFontColor('#9e9e9e');
  subRange.setFontSize(10);
  subRange.setHorizontalAlignment('center');
  dash.setRowHeight(2, 24);

  dash.setRowHeight(4, 90);
  writeKpiCard(dash, 4, 2, '📥 Total Income', totalIncome, '#e8f5e9', '#2e7d32');
  writeKpiCard(dash, 4, 3, '📤 Total Expenses', totalExpense, '#fce4ec', '#c62828');
  writeKpiCard(dash, 4, 4, '💼 Net Balance', totalIncome - totalExpense,
    totalIncome - totalExpense >= 0 ? '#e3f2fd' : '#fce4ec',
    totalIncome - totalExpense >= 0 ? '#1565c0' : '#c62828');
  writeKpiCard(dash, 4, 5, '🗓️ This Month Net', monthIncome - monthExpense,
    monthIncome - monthExpense >= 0 ? '#f3e5f5' : '#fce4ec',
    monthIncome - monthExpense >= 0 ? '#6a1b9a' : '#c62828');

  dash.setRowHeight(6, 30);
  const secRange = dash.getRange('B6:E6');
  secRange.merge();
  secRange.setValue('  THIS MONTH BREAKDOWN');
  secRange.setBackground('#0f3460');
  secRange.setFontColor('#ffffff');
  secRange.setFontSize(11);
  secRange.setFontWeight('bold');

  dash.setRowHeight(7, 70);
  writeKpiCard(dash, 7, 2, '📥 Month Income', monthIncome, '#e8f5e9', '#2e7d32');
  writeKpiCard(dash, 7, 3, '📤 Month Expenses', monthExpense, '#fce4ec', '#c62828');
  writeKpiCard(dash, 7, 4, '💹 Savings Rate',
    monthIncome > 0 ? ((monthIncome - monthExpense) / monthIncome * 100).toFixed(1) + '%' : 'N/A',
    '#fff8e1', '#f57f17', true);
  writeKpiCard(dash, 7, 5, '📊 # Transactions',
    data.filter(r => {
      const d = new Date(r[0]);
      return d.getMonth() === thisMonth && d.getFullYear() === thisYear;
    }).length, '#f3e5f5', '#6a1b9a', true);

  dash.setRowHeight(9, 30);
  const catTitle = dash.getRange('B9:D9');
  catTitle.merge();
  catTitle.setValue('  SPENDING BY CATEGORY (THIS MONTH)');
  catTitle.setBackground('#0f3460');
  catTitle.setFontColor('#ffffff');
  catTitle.setFontSize(10);
  catTitle.setFontWeight('bold');

  const sortedCats = Object.entries(catTotals).sort((a, b) => b[1] - a[1]);
  const maxCat = sortedCats.length > 0 ? sortedCats[0][1] : 1;

  sortedCats.forEach(([cat, amt], i) => {
    const row = 10 + i;
    dash.setRowHeight(row, 22);
    dash.getRange(row, 2).setValue(cat).setFontSize(10);
    dash.getRange(row, 3).setValue('S$ ' + amt.toFixed(2))
      .setFontSize(10).setFontWeight('bold').setFontColor('#c62828');
    const pct = Math.round((amt / maxCat) * 20);
    dash.getRange(row, 4).setValue('█'.repeat(pct))
      .setFontColor('#ef9a9a').setFontSize(9);
    if (i % 2 === 0) dash.getRange(row, 2, 1, 3).setBackground('#f5f5f5');
  });

  dash.setRowHeight(9, 30);
  const trendTitle = dash.getRange('G9:J9');
  trendTitle.merge();
  trendTitle.setValue('  MONTHLY TREND (LAST 6 MONTHS)');
  trendTitle.setBackground('#0f3460');
  trendTitle.setFontColor('#ffffff');
  trendTitle.setFontSize(10);
  trendTitle.setFontWeight('bold');

  const sortedMonths = Object.entries(monthlyData)
    .sort((a, b) => new Date('1 ' + b[0]) - new Date('1 ' + a[0]))
    .slice(0, 6)
    .reverse();

  dash.getRange(10, 7).setValue('Month').setFontWeight('bold').setFontSize(10);
  dash.getRange(10, 8).setValue('Income').setFontWeight('bold').setFontSize(10).setFontColor('#2e7d32');
  dash.getRange(10, 9).setValue('Expenses').setFontWeight('bold').setFontSize(10).setFontColor('#c62828');
  dash.getRange(10, 10).setValue('Net').setFontWeight('bold').setFontSize(10);

  sortedMonths.forEach(([month, vals], i) => {
    const row = 11 + i;
    dash.setRowHeight(row, 22);
    const net = vals.income - vals.expense;
    dash.getRange(row, 7).setValue(month).setFontSize(10);
    dash.getRange(row, 8).setValue('S$ ' + vals.income.toFixed(2)).setFontSize(10).setFontColor('#2e7d32');
    dash.getRange(row, 9).setValue('S$ ' + vals.expense.toFixed(2)).setFontSize(10).setFontColor('#c62828');
    dash.getRange(row, 10).setValue('S$ ' + net.toFixed(2)).setFontSize(10)
      .setFontColor(net >= 0 ? '#1565c0' : '#c62828').setFontWeight('bold');
    if (i % 2 === 0) dash.getRange(row, 7, 1, 4).setBackground('#f5f5f5');
  });

  Logger.log('Dashboard refreshed.');
}

function writeKpiCard(sheet, row, col, label, value, bg, color, isText) {
  const cell = sheet.getRange(row, col);
  cell.setBackground(bg);
  cell.setBorder(true, true, true, true, false, false, '#e0e0e0', SpreadsheetApp.BorderStyle.SOLID);
  cell.setVerticalAlignment('middle');
  cell.setHorizontalAlignment('center');
  cell.setWrap(true);
  const displayVal = isText ? value : 'S$ ' + (typeof value === 'number' ? value.toFixed(2) : value);
  cell.setValue(label + '\n' + displayVal);
  cell.setFontColor(color);
  cell.setFontWeight('bold');
  cell.setFontSize(12);
}

// ── Web App ──────────────────────────────────────────────────

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Dashboard')
    .setTitle('Expense Tracker')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getTransactions() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet || sheet.getLastRow() < 2) return [];
  const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 6).getValues();
  return data.map((row, i) => ({
    rowIndex: i + 1,
    date: row[0] ? Utilities.formatDate(new Date(row[0]), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss') : '',
    note: row[1],
    amount: row[2],
    category: row[3],
    type: row[4],
    source: row[5]
  }));
}

function getCategories() {
  return CATEGORIES;
}

function scanGmailManual() {
  const count = scanGmailNow();
  return { count, message: count > 0 ? count + ' new transactions found!' : 'No new transactions found.' };
}
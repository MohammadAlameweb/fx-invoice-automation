const FX_API_URL = 'https://api.frankfurter.dev/v1/latest?base=USD';

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('FX Invoice Tracker')
    .addItem('1. Initialize Demo Sheets', 'setupSheets')
    .addItem('2. Sync Live FX Rates (API)', 'syncLiveFxRates')
    .addItem('3. Flag Overdue Invoices', 'flagOverdueInvoices')
    .addToUi();
}

function fetchFxRates() {
  const response = UrlFetchApp.fetch(FX_API_URL, { muteHttpExceptions: true });
  if (response.getResponseCode() !== 200) {
    throw new Error('FX API error: HTTP ' + response.getResponseCode());
  }
  const data = JSON.parse(response.getContentText());
  const rates = data.rates || {};
  rates.USD = 1.0;
  return { date: data.date, rates: rates };
}

function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // 1. Setup Invoices sheet
  let inv = ss.getSheetByName('Invoices');
  if (!inv) inv = ss.insertSheet('Invoices');
  inv.clear();

  const headers = [
    'Invoice ID', 'Client', 'Issue Date', 'Due Date', 'Currency',
    'Original Amount', 'FX Rate (per 1 USD)', 'USD Equivalent',
    'Status', 'Source', 'Last Updated'
  ];
  inv.getRange(1, 1, 1, headers.length).setValues([headers])
    .setFontWeight('bold')
    .setBackground('#0F172A')
    .setFontColor('#FFFFFF')
    .setHorizontalAlignment('center');

  const sampleRows = [
    ['INV-2026-001', 'AeroTech GmbH',      '2026-11-10', '2026-12-01', 'EUR', 2400, '', '', 'Pending', 'Manual',  ''],
    ['INV-2026-002', 'Nordic Drone Labs',  '2026-11-18', '2026-12-05', 'GBP', 1850, '', '', 'Paid',    'Manual',  ''],
    ['INV-2026-003', 'Warsaw Avionics Sp.','2026-11-22', '2026-12-10', 'PLN', 6200, '', '', 'Pending', 'Manual',  ''],
    ['INV-2026-004', 'Maple Dynamics Inc.','2026-12-02', '2026-12-28', 'CAD', 3100, '', '', 'Pending', 'Manual',  ''],
    ['INV-2026-005', 'Alpine Sensors AG',  '2026-12-05', '2026-12-30', 'CHF', 1450, '', '', 'Paid',    'Manual',  ''],
    ['INV-2026-006', 'Pacific UAV Systems','2026-12-08', '2027-01-05', 'USD', 1900, '', '', 'Pending', 'Manual',  '']
  ];
  inv.getRange(2, 1, sampleRows.length, headers.length).setValues(sampleRows);
  inv.getRange(2, 6, 100, 1).setNumberFormat('#,##0.00');
  inv.getRange(2, 7, 100, 1).setNumberFormat('0.0000');
  inv.getRange(2, 8, 100, 1).setNumberFormat('$#,##0.00');
  inv.setFrozenRows(1);

  // 2. Setup Dashboard sheet
  let dash = ss.getSheetByName('Dashboard');
  if (!dash) dash = ss.insertSheet('Dashboard');
  dash.clear();

  dash.getRange('A1:D1').merge()
    .setValue('Automated Multi-Currency FX & Invoice Dashboard')
    .setFontSize(14).setFontWeight('bold')
    .setBackground('#0F172A').setFontColor('#FFFFFF');

  const kpiRows = [
    ['Metric', 'Value', 'Notes', ''],
    ['Total Invoiced (USD)', '=SUM(Invoices!H2:H)', 'Live Frankfurter FX conversion', ''],
    ['Paid Revenue (USD)', '=SUMIF(Invoices!I2:I,"Paid",Invoices!H2:H)', 'Settled invoices', ''],
    ['Pending Revenue (USD)', '=SUMIF(Invoices!I2:I,"Pending",Invoices!H2:H)', 'Awaiting payment (within due date)', ''],
    ['Overdue Revenue (USD)', '=SUMIF(Invoices!I2:I,"Overdue",Invoices!H2:H)', 'Action required', ''],
    ['Total Invoices', '=COUNTA(Invoices!A2:A)', 'All logged records', ''],
    ['Overdue Count', '=COUNTIF(Invoices!I2:I,"Overdue")', 'Auto-flagged by Apps Script', '']
  ];
  dash.getRange(3, 1, kpiRows.length, 4).setValues(kpiRows);
  dash.getRange('A3:D3').setFontWeight('bold').setBackground('#1E293B').setFontColor('#FFFFFF');
  dash.getRange('B4:B7').setNumberFormat('$#,##0.00').setFontWeight('bold');
  dash.getRange('B8:B9').setNumberFormat('#,##0').setFontWeight('bold');

  dash.getRange('A11:C11').setValues([['Currency', 'Invoice Count', 'Total (USD)']])
    .setFontWeight('bold').setBackground('#1E293B').setFontColor('#FFFFFF');

  const currencies = ['USD', 'EUR', 'GBP', 'PLN', 'CAD', 'CHF'];
  const currRows = currencies.map((c, idx) => {
    const r = 12 + idx;
    return [c, `=COUNTIF(Invoices!E$2:E, A${r})`, `=SUMIF(Invoices!E$2:E, A${r}, Invoices!H$2:H)`];
  });
  dash.getRange(12, 1, currRows.length, 3).setValues(currRows);
  dash.getRange('C12:C17').setNumberFormat('$#,##0.00');

  // Remove default Sheet1 if still present
  const sheet1 = ss.getSheetByName('Sheet1');
  if (sheet1 && ss.getSheets().length > 1) ss.deleteSheet(sheet1);

  syncLiveFxRates();
  flagOverdueInvoices();
  inv.autoResizeColumns(1, headers.length);
  dash.autoResizeColumns(1, 4);
  ss.toast('Demo sheets initialized with live FX rates!', 'FX Invoice Tracker', 5);
}

function syncLiveFxRates() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const inv = ss.getSheetByName('Invoices');
  if (!inv) return;

  const { date, rates } = fetchFxRates();
  const lastRow = inv.getLastRow();
  if (lastRow < 2) return;

  const data = inv.getRange(2, 1, lastRow - 1, 11).getValues();
  const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');

  for (let i = 0; i < data.length; i++) {
    const currency = String(data[i][4] || 'USD').trim().toUpperCase();
    const amount = Number(data[i][5]) || 0;
    const rate = rates[currency];
    if (rate) {
      data[i][6] = rate;
      data[i][7] = Math.round((amount / rate) * 100) / 100;
      data[i][10] = `${nowStr} (FX ${date})`;
    }
  }
  inv.getRange(2, 1, data.length, 11).setValues(data);
  ss.toast(`Synced live FX rates (${date}) from Frankfurter API.`, 'FX Invoice Tracker', 4);
}

function flagOverdueInvoices() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const inv = ss.getSheetByName('Invoices');
  if (!inv) return;

  const lastRow = inv.getLastRow();
  if (lastRow < 2) return;

  const today = new Date();
  today.setHours(0, 0, 0, 0);

  const range = inv.getRange(2, 1, lastRow - 1, 9);
  const values = range.getValues();

  for (let i = 0; i < values.length; i++) {
    const dueDate = new Date(values[i][3]);
    let status = String(values[i][8] || 'Pending').trim();

    if (status === 'Pending' && !isNaN(dueDate.getTime()) && dueDate < today) {
      status = 'Overdue';
      values[i][8] = status;
    }

    const cell = inv.getRange(i + 2, 9);
    cell.setHorizontalAlignment('center').setFontWeight('bold');
    if (status === 'Paid') {
      cell.setBackground('#DEF7EC').setFontColor('#03543F');
    } else if (status === 'Overdue') {
      cell.setBackground('#FDE8E8').setFontColor('#9B1C1C');
    } else {
      cell.setBackground('#FEF3C7').setFontColor('#92400E');
    }
  }
  range.setValues(values);
}

// Webhook endpoint for n8n & external automation tools
function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const inv = ss.getSheetByName('Invoices');

    const currency = String(payload.currency || 'USD').trim().toUpperCase();
    const amount = Number(payload.amount) || 0;
    const { date, rates } = fetchFxRates();
    const rate = rates[currency] || 1.0;
    const usdAmount = Math.round((amount / rate) * 100) / 100;
    const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');

    const newRow = [
      payload.invoice_id || 'INV-AUTO-' + Date.now().toString().slice(-4),
      payload.client || 'Unknown Client',
      payload.issue_date || date,
      payload.due_date || date,
      currency,
      amount,
      rate,
      usdAmount,
      payload.status || 'Pending',
      payload.source || 'n8n Webhook',
      `${nowStr} (FX ${date})`
    ];

    inv.appendRow(newRow);
    flagOverdueInvoices();

    return ContentService.createTextOutput(JSON.stringify({
      status: 'ok',
      invoice_id: newRow[0],
      currency: currency,
      fx_rate: rate,
      usd_equivalent: usdAmount
    })).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({
      status: 'error',
      message: err.message
    })).setMimeType(ContentService.MimeType.JSON);
  }
}
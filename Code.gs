// Loyverse sales pipeline and dashboard (Google Apps Script)
//
// Pulls receipts from the Loyverse POS API into a Google Sheet, keeps it in sync daily,
// and serves a web dashboard of sales and Google Analytics 4 website traffic.
//
// ===== CONFIG =====
// Set these in Project Settings > Script Properties. Never put them in the code:
//   LOYVERSE_TOKEN   Loyverse API access token
//   STORE_ID         Loyverse store ID
//   GA4_PROPERTY_ID  numeric Google Analytics 4 property ID (website traffic page)
//   ALLOWED_VIEWERS  comma-separated list of email addresses allowed to open the dashboard

function fetchAllPaginated_(endpoint, token, extraParams) {
  var results = [];
  var cursor = null;
  do {
    var url = 'https://api.loyverse.com/v1.0/' + endpoint + '?limit=250' + (extraParams || '');
    if (cursor) url += '&cursor=' + encodeURIComponent(cursor);
    var resp = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true });
    var data = JSON.parse(resp.getContentText());
    var key = Object.keys(data).filter(function (k) { return k !== 'cursor'; })[0];
    results = results.concat(data[key] || []);
    cursor = data.cursor;
  } while (cursor);
  return results;
}

function getCategories_(token) {
  var cats = fetchAllPaginated_('categories', token);
  var map = {};
  cats.forEach(function (c) { map[c.id] = c.name; });
  return map;
}

function getItemCategoryMap_(token) {
  var items = fetchAllPaginated_('items', token);
  var map = {};
  items.forEach(function (it) { map[it.id] = it.category_id; });
  return map;
}

function getEmployeeMap_(token) {
  var emps = fetchAllPaginated_('employees', token);
  var map = {};
  emps.forEach(function (e) { map[e.id] = e.name; });
  return map;
}

// Customer lookup — customer_id -> customer name, same pagination pattern as the other lookup maps
function getCustomerMap_(token) {
  var custs = fetchAllPaginated_('customers', token);
  var map = {};
  custs.forEach(function (c) { map[c.id] = c.name; });
  return map;
}

function getOrCreateSheet_(name) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(name);
  if (!sheet) sheet = ss.insertSheet(name);
  return sheet;
}

function ensureHeaders_(sheet) {
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(['Receipt Number', 'Receipt Date', 'Receipt Type', 'Item Name', 'SKU', 'Category',
                      'Quantity', 'Unit Price', 'Line Total', 'Line Discount', 'Payment Type', 'Employee',
                      'Customer ID', 'Customer Name']);
  }
}

// Writes one row per receipt line item.
// 1. Skips any receipt with cancelled_at set: voided/cancelled sales are excluded
//    entirely, matching Loyverse's own reports.
// 2. REFUND receipts come back from the API with a POSITIVE total_money, so summing
//    them blindly would overstate revenue. The sign of Quantity, Line Total and
//    Line Discount is flipped for REFUND receipts so a plain SUM() nets correctly
//    in the dashboard or any BI tool.
function writeReceiptsToSheet_(sheet, receipts, categories, itemCategoryMap, employeeMap, customerMap) {
  var rows = [];
  receipts.forEach(function (r) {
    if (r.cancelled_at) return; // skip voided/cancelled receipts entirely

    var paymentNames = (r.payments || []).map(function (p) { return p.name; });
    var paymentSummary = paymentNames.length > 1 ? 'Split (' + paymentNames.join(', ') + ')' : (paymentNames[0] || '');
    var customerName = r.customer_id ? (customerMap[r.customer_id] || '') : '';
    var isRefund = r.receipt_type === 'REFUND';
    var sign = isRefund ? -1 : 1;

    (r.line_items || []).forEach(function (li) {
      var categoryId = itemCategoryMap[li.item_id];
      var categoryName = categoryId ? (categories[categoryId] || 'Uncategorized') : 'Uncategorized';
      rows.push([
        r.receipt_number, r.receipt_date, r.receipt_type, li.item_name, li.sku, categoryName,
        sign * li.quantity, li.price, sign * li.total_money, sign * li.total_discount, paymentSummary,
        employeeMap[r.employee_id] || r.employee_id, r.customer_id || '', customerName
      ]);
    });
  });
  if (rows.length > 0) {
    sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
  }
}

// ===== ONE-TIME HISTORICAL BACKFILL (resumable — run/re-run until log says "Backfill complete") =====
function backfillReceipts() {
  var props = PropertiesService.getScriptProperties();
  var token = props.getProperty('LOYVERSE_TOKEN');
  var storeId = props.getProperty('STORE_ID');
  if (props.getProperty('BACKFILL_DONE') === 'true') { Logger.log('Backfill already complete.'); return; }

  var categories = getCategories_(token);
  var itemCategoryMap = getItemCategoryMap_(token);
  var employeeMap = getEmployeeMap_(token);
  var customerMap = getCustomerMap_(token);
  var sheet = getOrCreateSheet_('Raw Sales Data');
  ensureHeaders_(sheet);

  var cursor = props.getProperty('BACKFILL_CURSOR') || null;
  var startTime = Date.now();
  var maxRunMs = 5 * 60 * 1000; // stay under Apps Script's 6-min execution limit

  while (Date.now() - startTime < maxRunMs) {
    var url = 'https://api.loyverse.com/v1.0/receipts?limit=250&store_id=' + storeId;
    if (cursor) url += '&cursor=' + encodeURIComponent(cursor);
    var resp = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true });
    if (resp.getResponseCode() !== 200) { Logger.log('Error: ' + resp.getContentText()); break; }

    var data = JSON.parse(resp.getContentText());
    var receipts = data.receipts || [];
    if (receipts.length === 0) { props.setProperty('BACKFILL_DONE', 'true'); Logger.log('Backfill complete.'); return; }

    writeReceiptsToSheet_(sheet, receipts, categories, itemCategoryMap, employeeMap, customerMap);
    cursor = data.cursor;
    props.setProperty('BACKFILL_CURSOR', cursor || '');
    if (!cursor) { props.setProperty('BACKFILL_DONE', 'true'); Logger.log('Backfill complete.'); return; }
  }
  Logger.log('Paused mid-backfill — run again to continue from cursor: ' + cursor);
}

// ===== DAILY INCREMENTAL SYNC (run this after backfill is done) =====
// Locked with LockService so an overlapping manual run and scheduled trigger
// (or any other accidental double-call) can't both write and create duplicates.
function dailySync() {
  var lock = LockService.getScriptLock();
  var gotLock = lock.tryLock(5000); // wait up to 5s for the lock
  if (!gotLock) {
    Logger.log('dailySync() already running elsewhere — skipping this run to avoid duplicates.');
    return;
  }

  try {
    var props = PropertiesService.getScriptProperties();
    if (props.getProperty('BACKFILL_DONE') !== 'true') { backfillReceipts(); return; }

    var token = props.getProperty('LOYVERSE_TOKEN');
    var storeId = props.getProperty('STORE_ID');
    var lastSync = props.getProperty('LAST_SYNC_TIME') || new Date(0).toISOString();
    var categories = getCategories_(token);
    var itemCategoryMap = getItemCategoryMap_(token);
    var employeeMap = getEmployeeMap_(token);
    var customerMap = getCustomerMap_(token);
    var sheet = getOrCreateSheet_('Raw Sales Data');

    var cursor = null;
    do {
      var url = 'https://api.loyverse.com/v1.0/receipts?limit=250&store_id=' + storeId + '&created_at_min=' + encodeURIComponent(lastSync);
      if (cursor) url += '&cursor=' + encodeURIComponent(cursor);
      var resp = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true });
      var data = JSON.parse(resp.getContentText());
      writeReceiptsToSheet_(sheet, data.receipts || [], categories, itemCategoryMap, employeeMap, customerMap);
      cursor = data.cursor;
    } while (cursor);

    props.setProperty('LAST_SYNC_TIME', new Date().toISOString());

    // Catch receipts that were voided in Loyverse AFTER they were synced.
    // A failure here must never break the sync itself, so it is isolated.
    try {
      reconcileCancelledReceipts_(token, sheet, storeId, 60);
    } catch (err) {
      Logger.log('Reconcile step failed (sync itself succeeded): ' + err);
    }
  } finally {
    lock.releaseLock();
  }
}

function createDailyTrigger() {
  ScriptApp.newTrigger('dailySync').timeBased().everyDays(1).atHour(2).create();
}

// ===== ONE-TIME: backfill "Customer Name" onto rows that were written before this column existed =====
// Only needed for sheets created before the Customer Name column was added. Safe to run more than once.
function enrichCustomerNames() {
  var props = PropertiesService.getScriptProperties();
  var token = props.getProperty('LOYVERSE_TOKEN');
  var sheet = getOrCreateSheet_('Raw Sales Data');
  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  if (lastRow < 2) { Logger.log('No data rows to enrich.'); return; }

  var headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  var customerIdCol = headers.indexOf('Customer ID') + 1;
  var customerNameCol = headers.indexOf('Customer Name') + 1;

  if (customerIdCol === 0) { Logger.log('No "Customer ID" column found — nothing to enrich.'); return; }
  if (customerNameCol === 0) {
    // Header predates this column: add it at the end and use that position
    customerNameCol = lastCol + 1;
    sheet.getRange(1, customerNameCol).setValue('Customer Name');
  }

  var customerMap = getCustomerMap_(token);
  var idValues = sheet.getRange(2, customerIdCol, lastRow - 1, 1).getValues();
  var nameValues = sheet.getRange(2, customerNameCol, lastRow - 1, 1).getValues();

  var updated = 0;
  for (var i = 0; i < idValues.length; i++) {
    var custId = idValues[i][0];
    var currentName = nameValues[i][0];
    if (custId && !currentName) {
      nameValues[i][0] = customerMap[custId] || '';
      updated++;
    }
  }

  sheet.getRange(2, customerNameCol, nameValues.length, 1).setValues(nameValues);
  Logger.log('Enrichment complete — filled Customer Name on ' + updated + ' rows.');
}

// ===== ONE-TIME: de-duplicate rows in "Raw Sales Data" =====
// Run this once manually, AFTER duplicating the sheet as a backup.
// Reads all rows, keeps only the first occurrence of each exact duplicate,
// then rewrites the data range in one batch instead of deleting rows one at a time
// (row-by-row deleteRow() calls will time out on large sheets).
function deduplicateRawSalesData() {
  var sheet = getOrCreateSheet_('Raw Sales Data');
  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  if (lastRow < 2) { Logger.log('No data rows to check.'); return; }

  var range = sheet.getRange(2, 1, lastRow - 1, lastCol);
  var values = range.getValues();

  var seen = {};
  var uniqueRows = [];
  var duplicateCount = 0;

  for (var i = 0; i < values.length; i++) {
    var key = values[i].map(function (v) {
      return (v instanceof Date) ? v.toString() : v;
    }).join('||');

    if (seen[key]) {
      duplicateCount++;
    } else {
      seen[key] = true;
      uniqueRows.push(values[i]);
    }
  }

  if (duplicateCount === 0) {
    Logger.log('No duplicates found. Nothing to do.');
    return;
  }

  range.clearContent();
  if (uniqueRows.length > 0) {
    sheet.getRange(2, 1, uniqueRows.length, lastCol).setValues(uniqueRows);
  }

  Logger.log('De-duplication complete. Removed ' + duplicateCount + ' duplicate row(s). ' +
             uniqueRows.length + ' unique rows remain.');
}

// Google Sheets can turn a receipt number such as "1-5831" into a date (January 5831)
// when it is written to a cell. This converts such a cell back to "1-5831" so it can
// be compared with the number Loyverse reports. Plain text is just trimmed.
function normReceiptNumber_(v) {
  if (v instanceof Date) return (v.getMonth() + 1) + '-' + v.getFullYear();
  return String(v).trim();
}

// ===== REMOVE RECEIPTS VOIDED AFTER THEY WERE SYNCED =====
// writeReceiptsToSheet_ only skips a cancelled receipt if it was already cancelled
// when first synced. A sale voided later stays in the sheet at full value, which
// overstates revenue. This asks Loyverse for every receipt updated in the last
// `daysBack` days (a void counts as an update), finds the ones with cancelled_at
// set, and deletes their rows from "Raw Sales Data". Safe to run repeatedly.
function reconcileCancelledReceipts_(token, sheet, storeId, daysBack) {
  var since = new Date(Date.now() - daysBack * 24 * 60 * 60 * 1000).toISOString();
  var receipts = fetchAllPaginated_('receipts', token,
    '&store_id=' + storeId + '&updated_at_min=' + encodeURIComponent(since));

  var cancelled = {};
  var cancelledList = [];
  receipts.forEach(function (r) {
    if (r.cancelled_at) {
      cancelled[String(r.receipt_number)] = true;
      cancelledList.push(String(r.receipt_number));
    }
  });

  if (cancelledList.length === 0) {
    Logger.log('Reconcile: no cancelled receipts in the last ' + daysBack + ' days.');
    return 0;
  }
  Logger.log('Reconcile: ' + cancelledList.length + ' cancelled receipt(s) found in the window: ' +
             cancelledList.slice(0, 30).join(', ') + (cancelledList.length > 30 ? ' ...' : ''));

  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return 0;
  var ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();

  // Group matching rows into contiguous runs (a receipt's line items sit together),
  // so deleting takes a handful of calls instead of one per row.
  var runs = [];
  var runStart = null, runLen = 0;
  for (var i = 0; i < ids.length; i++) {
    var hit = cancelled[normReceiptNumber_(ids[i][0])] === true;
    if (hit) {
      if (runStart === null) { runStart = i + 2; runLen = 1; } else { runLen++; }
    } else if (runStart !== null) {
      runs.push([runStart, runLen]);
      runStart = null; runLen = 0;
    }
  }
  if (runStart !== null) runs.push([runStart, runLen]);

  // Delete bottom-up so earlier row numbers stay valid.
  var removed = 0;
  for (var j = runs.length - 1; j >= 0; j--) {
    sheet.deleteRows(runs[j][0], runs[j][1]);
    removed += runs[j][1];
  }

  Logger.log('Reconcile: removed ' + removed + ' row(s) belonging to cancelled receipts.');
  if (removed === 0) {
    Logger.log('Reconcile WARNING: cancelled receipts exist in Loyverse but none matched the Receipt ' +
               'Number column. The number format in the sheet may differ from Loyverse; check normReceiptNumber_().');
    var sample = ids.slice(0, 3).map(function (r) {
      return (r[0] instanceof Date ? 'Date' : typeof r[0]) + ':' + String(r[0]);
    }).join(' | ');
    Logger.log('Sample of Receipt Number cells (type:value): ' + sample);
  }
  return removed;
}

// ===== ONE-TIME CLEANUP: run once now to remove voided sales already sitting in the sheet =====
// Looks back 120 days. After this, dailySync() keeps things clean automatically.
function removeCancelledReceiptsOnce() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) { Logger.log('Another run is in progress. Try again in a minute.'); return; }
  try {
    var props = PropertiesService.getScriptProperties();
    var token = props.getProperty('LOYVERSE_TOKEN');
    var storeId = props.getProperty('STORE_ID');
    var sheet = getOrCreateSheet_('Raw Sales Data');
    reconcileCancelledReceipts_(token, sheet, storeId, 120);
  } finally {
    lock.releaseLock();
  }
}


// ===== WEB APP DASHBOARD =====
// Deploy as a web app from the same Apps Script project as the pipeline above.
// Access is limited to the email addresses in the ALLOWED_VIEWERS script property.

function getAllowedViewers_() {
  var raw = PropertiesService.getScriptProperties().getProperty('ALLOWED_VIEWERS') || '';
  return raw.split(',')
    .map(function (x) { return x.toLowerCase().trim(); })
    .filter(function (x) { return x !== ''; });
}

function doGet(e) {
  // Compare emails case-insensitively and ignore stray spaces.
  var viewerEmail = (Session.getActiveUser().getEmail() || '').toLowerCase().trim();
  var allowed = getAllowedViewers_();

  if (allowed.indexOf(viewerEmail) === -1) {
    // Show which account the script actually saw, so a mismatch is easy to diagnose.
    // A blank value means Google did not share the viewer's email with the script
    // (happens when the web app runs as "Me" and the viewer is outside your Workspace domain).
    var seen = viewerEmail ? viewerEmail : '(blank: email not shared with the script)';
    return HtmlService.createHtmlOutput(
      '<div style="font-family:sans-serif;padding:40px;color:#4A525A;">' +
      'You don\'t have access to this dashboard. Contact the owner if you believe this is a mistake.' +
      '<p style="font-size:13px;color:#8D97A0;">Account seen by the dashboard: ' + seen + '</p>' +
      '</div>'
    );
  }
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Sales Dashboard')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// Reads "Raw Sales Data" and returns everything the dashboard needs in one call.
// - KPIs: respect BOTH the date range and the category filter.
// - revenueTrend / qtyTrend: all-time by year/month, respect the category filter
//   only — a YoY chart scoped to a short date range wouldn't show full years.
// - categoriesByRevenue / categoriesByUnits: respect the date range filter, but
//   NEVER the category filter — otherwise the dropdown (populated from this same
//   list on first load) would collapse to a single entry once a category is chosen.
function getDashboardData(rangeStart, rangeEnd, categoryFilter) {
  var sheet = getOrCreateSheet_('Raw Sales Data');
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return { error: 'No data available yet.' };

  var data = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();
  // Columns: 0 Receipt Number, 1 Receipt Date, 2 Receipt Type, 3 Item Name, 4 SKU,
  // 5 Category, 6 Quantity, 7 Unit Price, 8 Line Total, 9 Line Discount,
  // 10 Payment Type, 11 Employee, 12 Customer ID, 13 Customer Name

  var start = rangeStart ? new Date(rangeStart) : null;
  var end = rangeEnd ? new Date(rangeEnd + 'T23:59:59') : null;
  var hasDateRange = !!(start && end);
  var hasCategoryFilter = categoryFilter && categoryFilter !== '';

  var current = [];
  var priorYear = [];
  var revenueByYearMonth = {};
  var qtyByYearMonth = {};
  var categoryTotals = {}; // date-range scoped, but always all-category

  data.forEach(function (row) {
    var date = new Date(row[1]);
    var yearKey = date.getFullYear();
    var month = date.getMonth();
    var revenue = Number(row[8]) || 0;
    var units = Number(row[6]) || 0;
    var category = row[5] || 'Uncategorized';
    var matchesCategory = !hasCategoryFilter || category === categoryFilter;
    var matchesDateRange = !hasDateRange || (date >= start && date <= end);

    // Category breakdown charts: respect the date range, ignore the category filter.
    if (matchesDateRange) {
      if (!categoryTotals[category]) categoryTotals[category] = { revenue: 0, units: 0 };
      categoryTotals[category].revenue += revenue;
      categoryTotals[category].units += units;
    }

    if (!matchesCategory) return; // everything below respects the category filter

    // Trend charts: always all-time, regardless of the date range picker.
    if (!revenueByYearMonth[yearKey]) revenueByYearMonth[yearKey] = {};
    revenueByYearMonth[yearKey][month] = (revenueByYearMonth[yearKey][month] || 0) + revenue;

    if (!qtyByYearMonth[yearKey]) qtyByYearMonth[yearKey] = {};
    qtyByYearMonth[yearKey][month] = (qtyByYearMonth[yearKey][month] || 0) + units;

    // KPIs: respect both the date range and the category filter.
    if (hasDateRange) {
      if (matchesDateRange) current.push(row);

      var priorStart = new Date(start); priorStart.setFullYear(priorStart.getFullYear() - 1);
      var priorEnd = new Date(end); priorEnd.setFullYear(priorEnd.getFullYear() - 1);
      if (date >= priorStart && date <= priorEnd) priorYear.push(row);
    } else {
      current.push(row);
    }
  });

  function summarize(rows) {
    var revenue = 0, units = 0;
    var receiptSet = {};
    rows.forEach(function (row) {
      revenue += Number(row[8]) || 0;
      units += Number(row[6]) || 0;
      receiptSet[row[0]] = true;
    });
    var transactions = Object.keys(receiptSet).length;
    return {
      revenue: revenue,
      units: units,
      transactions: transactions,
      avgTransaction: transactions > 0 ? revenue / transactions : 0
    };
  }

  function pctChange(curr, prior) {
    if (!prior) return null;
    return ((curr - prior) / Math.abs(prior)) * 100;
  }

  var currentSummary = summarize(current);
  var priorSummary = hasDateRange ? summarize(priorYear) : null;

  var kpis = {
    revenue: currentSummary.revenue,
    revenueChangePct: hasDateRange ? pctChange(currentSummary.revenue, priorSummary.revenue) : null,
    units: currentSummary.units,
    unitsChangePct: hasDateRange ? pctChange(currentSummary.units, priorSummary.units) : null,
    transactions: currentSummary.transactions,
    transactionsChangePct: hasDateRange ? pctChange(currentSummary.transactions, priorSummary.transactions) : null,
    avgTransaction: currentSummary.avgTransaction,
    avgTransactionChangePct: hasDateRange ? pctChange(currentSummary.avgTransaction, priorSummary.avgTransaction) : null
  };

  function buildTrend(byYearMonth) {
    var years = Object.keys(byYearMonth).sort();
    return years.map(function (year) {
      var monthsObj = byYearMonth[year];
      var values = [];
      for (var m = 0; m < 12; m++) values.push(monthsObj[m] || 0);
      return { year: year, values: values };
    });
  }

  var categoriesByRevenue = Object.keys(categoryTotals)
    .map(function (cat) { return { category: cat, value: categoryTotals[cat].revenue }; })
    .sort(function (a, b) { return b.value - a.value; });

  var categoriesByUnits = Object.keys(categoryTotals)
    .map(function (cat) { return { category: cat, value: categoryTotals[cat].units }; })
    .sort(function (a, b) { return b.value - a.value; });

  return {
    kpis: kpis,
    revenueTrend: buildTrend(revenueByYearMonth),
    qtyTrend: buildTrend(qtyByYearMonth),
    categoriesByRevenue: categoriesByRevenue,
    categoriesByUnits: categoriesByUnits
  };
}


// ===== WEBSITE TRAFFIC (Google Analytics 4) =====
// Setup needed once:
//  1. Editor > Services (+) > "Google Analytics Data API" > Add. Keep the identifier: AnalyticsData
//  2. Project Settings > Script Properties > add GA4_PROPERTY_ID = the numeric GA4 property ID
//     (Google Analytics > Admin > Property details > Property ID)
//  3. The Google account this web app runs as must have at least Viewer access to that property.
//  4. Run testTrafficAccess() once from the editor to authorise and verify, then deploy a NEW VERSION.

var TRAFFIC_TOP_N_ = 10;
var DAY_MS_ = 24 * 60 * 60 * 1000;

function parseYmd_(s) {
  var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(s));
  if (!m) return null;
  return new Date(Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3])));
}

function fmtYmd_(d) {
  return Utilities.formatDate(d, 'UTC', 'yyyy-MM-dd');
}

function gaRows_(report) {
  return (report && report.rows) ? report.rows : [];
}

function cleanGaLabel_(v) {
  if (v === '(not set)' || v === '' || v === null || v === undefined) return 'Unknown';
  if (v === '(direct)') return 'Direct';
  if (v === '(none)') return 'None';
  return v;
}

function gaPairs_(report) {
  return gaRows_(report).map(function (row) {
    return {
      category: cleanGaLabel_(row.dimensionValues[0].value),
      value: Number(row.metricValues[0].value) || 0
    };
  });
}

function getTrafficData(rangeStart, rangeEnd) {
  try {
    var rawId = PropertiesService.getScriptProperties().getProperty('GA4_PROPERTY_ID');
    if (!rawId) {
      return { error: 'GA4_PROPERTY_ID is not set. Add it in Project Settings > Script Properties ' +
                      '(Google Analytics > Admin > Property details shows the numeric Property ID).' };
    }
    var propertyId = String(rawId).replace(/\D/g, '');

    var endDate = rangeEnd ? parseYmd_(rangeEnd) : parseYmd_(fmtYmd_(new Date()));
    var startDate = rangeStart ? parseYmd_(rangeStart) : (endDate ? new Date(endDate.getTime() - 29 * DAY_MS_) : null);
    if (!startDate || !endDate) return { error: 'Invalid date range.' };
    if (startDate.getTime() > endDate.getTime()) { var tmp = startDate; startDate = endDate; endDate = tmp; }

    var days = Math.round((endDate.getTime() - startDate.getTime()) / DAY_MS_) + 1;
    if (days > 1100) return { error: 'Please choose a range of 3 years or less.' };

    // The comparison period is the same number of days immediately before the chosen range.
    var prevEnd = new Date(startDate.getTime() - DAY_MS_);
    var prevStart = new Date(prevEnd.getTime() - (days - 1) * DAY_MS_);

    var cur = { startDate: fmtYmd_(startDate), endDate: fmtYmd_(endDate) };
    var prev = { startDate: fmtYmd_(prevStart), endDate: fmtYmd_(prevEnd) };
    var parent = 'properties/' + propertyId;

    function topRequest(dimension, metric) {
      return {
        dateRanges: [cur],
        dimensions: [{ name: dimension }],
        metrics: [{ name: metric }],
        orderBys: [{ metric: { metricName: metric }, desc: true }],
        limit: String(TRAFFIC_TOP_N_)
      };
    }

    var kpiKeys = ['activeUsers', 'sessions', 'pageViews', 'newUsers', 'engagementRate', 'avgSessionDuration'];

    // A batch holds at most 5 reports, so this takes two calls.
    var first = AnalyticsData.Properties.batchRunReports({ requests: [
      { dateRanges: [cur, prev],
        metrics: [{ name: 'activeUsers' }, { name: 'sessions' }, { name: 'screenPageViews' },
                  { name: 'newUsers' }, { name: 'engagementRate' }, { name: 'averageSessionDuration' }] },
      { dateRanges: [cur],
        dimensions: [{ name: 'date' }],
        metrics: [{ name: 'activeUsers' }, { name: 'sessions' }],
        orderBys: [{ dimension: { dimensionName: 'date' } }],
        limit: '2000' },
      topRequest('sessionDefaultChannelGroup', 'sessions'),
      topRequest('sessionSource', 'sessions'),
      topRequest('pagePath', 'screenPageViews')
    ] }, parent);

    var second = AnalyticsData.Properties.batchRunReports({ requests: [
      topRequest('deviceCategory', 'sessions'),
      topRequest('country', 'activeUsers'),
      topRequest('city', 'activeUsers')
    ] }, parent);

    // KPI totals: with two date ranges GA adds a "dateRange" dimension (date_range_0 / date_range_1).
    var kpis = {};
    kpiKeys.forEach(function (k) { kpis[k] = { value: 0, prev: 0 }; });
    gaRows_(first.reports[0]).forEach(function (row) {
      var which = (row.dimensionValues && row.dimensionValues[0]) ? row.dimensionValues[0].value : 'date_range_0';
      var slot = (which === 'date_range_1') ? 'prev' : 'value';
      kpiKeys.forEach(function (k, i) { kpis[k][slot] = Number(row.metricValues[i].value) || 0; });
    });

    // Daily trend, with days that had no traffic filled in as zero so the lines stay continuous.
    var byDate = {};
    gaRows_(first.reports[1]).forEach(function (row) {
      byDate[row.dimensionValues[0].value] = {
        users: Number(row.metricValues[0].value) || 0,
        sessions: Number(row.metricValues[1].value) || 0
      };
    });
    var trend = [];
    for (var t = startDate.getTime(); t <= endDate.getTime(); t += DAY_MS_) {
      var d = new Date(t);
      var v = byDate[Utilities.formatDate(d, 'UTC', 'yyyyMMdd')] || { users: 0, sessions: 0 };
      trend.push({ date: fmtYmd_(d), users: v.users, sessions: v.sessions });
    }

    return {
      range: { start: cur.startDate, end: cur.endDate, prevStart: prev.startDate, prevEnd: prev.endDate },
      kpis: kpis,
      trend: trend,
      channels: gaPairs_(first.reports[2]),
      sources: gaPairs_(first.reports[3]),
      pages: gaPairs_(first.reports[4]),
      devices: gaPairs_(second.reports[0]),
      countries: gaPairs_(second.reports[1]),
      cities: gaPairs_(second.reports[2])
    };
  } catch (err) {
    var msg = String(err && err.message ? err.message : err);
    if (msg.indexOf('AnalyticsData') !== -1) {
      msg = 'The Google Analytics Data API service is not added to this script yet ' +
            '(Editor > Services > Google Analytics Data API, identifier AnalyticsData).';
    }
    return { error: msg };
  }
}

// Run once from the editor: authorises the Analytics scope and confirms the property is readable.
function testTrafficAccess() {
  var rawId = PropertiesService.getScriptProperties().getProperty('GA4_PROPERTY_ID');
  if (!rawId) { Logger.log('GA4_PROPERTY_ID is not set in Script Properties.'); return; }
  var propertyId = String(rawId).replace(/\D/g, '');
  var report = AnalyticsData.Properties.runReport({
    dateRanges: [{ startDate: '7daysAgo', endDate: 'today' }],
    metrics: [{ name: 'activeUsers' }, { name: 'sessions' }]
  }, 'properties/' + propertyId);
  var rows = gaRows_(report);
  if (rows.length === 0) {
    Logger.log('Connected to property ' + propertyId + ', but it recorded no traffic in the last 7 days.');
  } else {
    Logger.log('Connected to property ' + propertyId + '. Last 7 days: ' +
               rows[0].metricValues[0].value + ' active users, ' +
               rows[0].metricValues[1].value + ' sessions.');
  }
}
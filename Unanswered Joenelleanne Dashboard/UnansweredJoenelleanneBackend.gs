/**
 * UnansweredJoenelleanneBackend.gs
 * ──────────────────────────────
 * Google Apps Script backend for the Anti-Fraud Production Tracker
 * that reads reference data from the "Unanswered Joenelleanne" tab.
 *
 * Setup:
 *   1. Import "HP FILES.xlsx" into a Google Sheet (File > Import). Keep the
 *      tab named "Unanswered Joenelleanne" (or set SHEET_NAME below).
 *   2. In that Sheet: Extensions > Apps Script.
 *   3. Add this script file AND an "Index" HTML file (File > New > HTML,
 *      name it "Index", paste Index.html from this folder).
 *   4. Deploy > New deployment > Web app
 *        Execute as: Me
 *        Who has access: Anyone
 *   5. Open the /exec URL in a browser to view the dashboard.
 *
 * Data contract with the frontend:
 *   getDashboardData() returns a JSON STRING (Index.html JSON.parse()s it)
 *   with every KPI and report pre-computed so the page stays fast even as
 *   the sheet grows. See buildPayload_() for the exact shape.
 */

var SHEET_NAME = "Unanswered Joenelleanne";

// Sentinel date-filter keys the frontend passes to getDashboardData().
var FILTER_ALL = "All";
var FILTER_NO_DATE = "__no_date__";

// Exact column names we read (resolved case-insensitively, whitespace ignored,
// newlines collapsed). These match the headers in "Unanswered Joenelleanne".
var COLS = {
  orderNo: "order_no",
  dateInvestigated: "date investigated",
  investigator: "investigator",
  agentName: "agent_name",
  client1: "client connection status 1st attempt",
  client2: "client connection status 2nd attempt",
  client3: "client connection status 3rd attempt",
  personalConn: "personal reference connection status",
  workConn: "work reference connection status",
  clientEwallet: "client's number e-wallet check",
  personalEwallet: "personal reference e-wallet check",
  workEwallet: "work reference e-wallet check",
  payState: "pay state",
  fraudType: "fraud type",
  investigationStatus: "investigation status",
  welcomeCall: "welcome call status"
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Anti-Fraud Production Tracker')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * Entry point for the frontend. Returns all KPIs and reports as a JSON string.
 * `dateKey` optionally filters to one "Date of Data" value (Date Investigated):
 *   - omitted / "All"   -> all rows
 *   - "yyyy-MM-dd"      -> only rows with that investigation date
 *   - "__no_date__"     -> only rows with no investigation date
 */
function getDashboardData(dateKey) {
  var rows = readRows_();

  var availableDates = availableDates_(rows);
  var hasNoDate = rows.some(function (r) { return r.dateOfDataKey === ''; });

  var payload = buildPayload_(filterRows_(rows, dateKey));
  payload.meta.availableDates = availableDates;
  payload.meta.hasNoDate = hasNoDate;
  payload.meta.filterDate = (dateKey && dateKey !== FILTER_ALL) ? dateKey : FILTER_ALL;

  return JSON.stringify(payload);
}

// ─────────────────────────────────────────────────────────────────────────────
// Read
// ─────────────────────────────────────────────────────────────────────────────

/** Reads the tab and returns one object per processed application (order_no row). */
function readRows_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    throw new Error('Sheet "' + SHEET_NAME + '" was not found. Rename the tab or update SHEET_NAME in the script.');
  }

  var values = sheet.getDataRange().getValues();
  if (!values || values.length < 2) {
    throw new Error('Sheet "' + SHEET_NAME + '" has no data rows.');
  }

  var scanLimit = Math.min(values.length, 20);
  var headerRowIndex = -1;
  for (var r = 0; r < scanLimit; r++) {
    if (containsCell_(values[r], 'order_no')) { headerRowIndex = r; break; }
  }
  if (headerRowIndex < 0) {
    for (var r2 = 0; r2 < scanLimit; r2++) {
      if (!isBlankRow_(values[r2])) { headerRowIndex = r2; break; }
    }
  }
  if (headerRowIndex < 0) {
    throw new Error('Could not find the header row in "' + SHEET_NAME + '".');
  }

  var header = values[headerRowIndex];
  var colIndex = {};
  for (var c = 0; c < header.length; c++) {
    var h = header[c];
    if (h !== null && h !== undefined && String(h).trim() !== '') {
      colIndex[normalizeHeader_(h)] = c;
    }
  }

  function at(key) {
    return get_(row, colIndex[COLS[key]]);
  }

  var rows = [];
  for (var ri = headerRowIndex + 1; ri < values.length; ri++) {
    var row = values[ri];
    if (isBlankRow_(row)) continue;

    var doi = at('dateInvestigated');
    var orderNo = at('orderNo');

    // Only rows that represent a processed application (have an Order No).
    if (orderNo === '') continue;

    rows.push({
      orderNo: orderNo,
      dateOfDataKey: doi ? doi.substring(0, 10) : '',
      investigator: at('investigator'),
      agentName: at('agentName'),
      client1: normConn_(at('client1')),
      client2: normConn_(at('client2')),
      client3: normConn_(at('client3')),
      personalConn: normConn_(at('personalConn')),
      workConn: normConn_(at('workConn')),
      clientEwallet: normEwallet_(at('clientEwallet')),
      personalEwallet: normEwallet_(at('personalEwallet')),
      workEwallet: normEwallet_(at('workEwallet')),
      payState: normPay_(at('payState')),
      fraudType: at('fraudType'),
      investigationStatus: at('investigationStatus'),
      welcomeCall: normWelcome_(at('welcomeCall'))
    });
  }
  return rows;
}

/** Cell -> trimmed string. Dates -> 'yyyy-MM-dd HH:mm:ss'. Blanks -> ''. */
function get_(row, i) {
  if (i === undefined || i === null || i < 0 || i >= row.length) return '';
  var v = row[i];
  if (v instanceof Date) {
    return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
  }
  if (v === null || v === undefined) return '';
  return String(v).trim();
}

function normalizeHeader_(h) {
  return String(h).toLowerCase().replace(/\s+/g, ' ').trim();
}

function isBlankRow_(row) {
  for (var c = 0; c < row.length; c++) {
    var v = row[c];
    if (v !== null && v !== undefined && String(v).trim() !== '') return false;
  }
  return true;
}

function containsCell_(row, target) {
  var t = String(target).toLowerCase();
  for (var c = 0; c < row.length; c++) {
    var v = row[c];
    if (v !== null && v !== undefined && String(v).toLowerCase().replace(/\s+/g, ' ').trim() === t) return true;
  }
  return false;
}

// ─────────────────────────────────────────────────────────────────────────────
// Value normalisation (spelling / casing variants in the sheet)
// ─────────────────────────────────────────────────────────────────────────────

/** Connection status -> Reachable / Unreachable / Dropped or Hanged / NA. */
function normConn_(v) {
  if (!v) return '';
  var s = String(v).trim();
  if (!s) return '';
  var low = s.toLowerCase();
  if (low.indexOf('unreach') >= 0) return 'Unreachable';
  if (low.indexOf('dropped') >= 0 || low.indexOf('hang') >= 0) return 'Dropped or Hanged';
  if (low === 'na' || low.indexOf('na/') === 0 || low.indexOf('already reached') >= 0) return 'NA / Already Reached the Client';
  if (low.indexOf('reach') >= 0) return 'Reachable';
  return s;
}

/** E-wallet check -> the user's fixed set of categories. */
function normEwallet_(v) {
  if (!v) return '';
  var s = String(v).trim();
  if (!s) return '';
  var low = s.toLowerCase();
  if (low.indexOf('mismatch') >= 0) return "Mismatched / Not the client's name";
  if (low.indexOf('not the client') >= 0) return "Mismatched / Not the client's name";
  if (low.indexOf('immediate family') >= 0) return 'Different Name but Immediate Family';
  if (low.indexOf('different name') >= 0) return 'Different Name but Immediate Family';
  if (low.indexOf('not registered') >= 0) return 'Not Registered';
  if (low.indexOf('not verified') >= 0 || low.indexOf('non-verified') >= 0 || low.indexOf('non verified') >= 0) return 'Not Verified';
  if (low.indexOf('restricted') >= 0) return 'Restricted';
  if (low.indexOf('matched') >= 0) return 'Matched / Same Name';
  if (low === 'na' || low.indexOf('na/') === 0) return 'NA';
  return s;
}

/** Pay state -> Paid FPD / Fully Paid / Not Yet Due / Still Overdue. */
function normPay_(v) {
  if (!v) return '';
  var s = String(v).trim();
  if (!s) return '';
  var low = s.toLowerCase();
  if (low.indexOf('paid fpd') >= 0) return 'Paid FPD';
  if (low.indexOf('fully paid') >= 0) return 'Fully Paid';
  if (low.indexOf('not yet due') >= 0) return 'Not Yet Due';
  if (low.indexOf('overdue') >= 0) return 'Still Overdue';
  return s;
}

/** Welcome call status (manual column) -> tidy labels. */
function normWelcome_(v) {
  if (!v) return '';
  var s = String(v).trim();
  if (!s) return '';
  var low = s.toLowerCase();
  if (low.indexOf('wecome') >= 0 || low.indexOf('welcome') >= 0) return 'Did Not Receive Any Welcome Call';
  if (low.indexOf('not answered') >= 0) return 'Not Answered';
  if (low.indexOf('answered') >= 0) return 'Answered';
  return s;
}

// ─────────────────────────────────────────────────────────────────────────────
// Compute
// ─────────────────────────────────────────────────────────────────────────────

function buildPayload_(rows) {
  var total = rows.length;

  // "Investigated" = a Date Investigated (Date of Data) is recorded.
  var investigatedCount = rows.filter(function (r) { return r.dateOfDataKey !== ''; }).length;

  // Top fraud agent: the sales agent (agent_name) with the most applications
  // in this investigation list.
  var agentMap = countMap_(rows, function (r) { return r.agentName || 'Unknown Agent'; });
  var agentBreakdown = sortEntries_(agentMap, total);
  var topFraudAgent = topTies_(agentBreakdown);

  // Top investigation status / fraud type (only rows that have a value).
  var topInvestigationStatus = topEntryNonEmpty_(rows, function (r) { return r.investigationStatus; });
  var topFraudType = topEntryNonEmpty_(rows, function (r) { return r.fraudType; });

  var reports = {
    investigator: report_(rows, function (r) { return r.investigator; }, 'unassigned'),
    clientConnection1: report_(rows, function (r) { return r.client1; }, 'not yet filled'),
    clientConnection2: report_(rows, function (r) { return r.client2; }, 'not yet filled'),
    clientConnection3: report_(rows, function (r) { return r.client3; }, 'not yet filled'),
    personalReferenceConnection: report_(rows, function (r) { return r.personalConn; }, 'not yet filled'),
    workReferenceConnection: report_(rows, function (r) { return r.workConn; }, 'not yet filled'),
    clientEwallet: report_(rows, function (r) { return r.clientEwallet; }, 'not yet filled'),
    personalReferenceEwallet: report_(rows, function (r) { return r.personalEwallet; }, 'not yet filled'),
    workReferenceEwallet: report_(rows, function (r) { return r.workEwallet; }, 'not yet filled'),
    payState: report_(rows, function (r) { return r.payState; }, 'not yet filled'),
    fraudType: report_(rows, function (r) { return r.fraudType; }, 'not yet filled'),
    investigationStatus: report_(rows, function (r) { return r.investigationStatus; }, 'not yet filled'),
    welcomeCallStatus: report_(rows, function (r) { return r.welcomeCall; }, 'not yet filled')
  };

  return {
    meta: {
      sheetName: SHEET_NAME,
      generatedAt: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss'),
      totalApplications: total,
      investigatedCount: investigatedCount,
      pendingInvestigation: total - investigatedCount
    },
    kpis: {
      totalApplications: total,
      investigatedCount: investigatedCount,
      investigationRate: total ? investigatedCount / total * 100 : 0,
      topFraudAgent: topFraudAgent,
      topInvestigationStatus: topInvestigationStatus,
      topFraudType: topFraudType
    },
    reports: reports
  };
}

/**
 * Builds one report: non-empty values grouped into {name, count, percentage},
 * plus a count of rows still pending (blank / not yet filled).
 */
function report_(rows, keyFn, pendingLabel) {
  var map = {};
  var pending = 0;
  rows.forEach(function (r) {
    var k = keyFn(r);
    if (!k) { pending++; return; }
    map[k] = (map[k] || 0) + 1;
  });
  return {
    items: sortEntries_(map, rows.length),
    pending: pending,
    pendingLabel: pendingLabel || 'not yet filled'
  };
}

// ─────────────────────────────────────────────────────────────────────────────
// Aggregation helpers
// ─────────────────────────────────────────────────────────────────────────────

function countMap_(rows, keyFn) {
  var map = {};
  rows.forEach(function (r) {
    var k = keyFn(r);
    if (k === null || k === undefined) k = '';
    map[k] = (map[k] || 0) + 1;
  });
  return map;
}

function sortEntries_(map, total) {
  var entries = [];
  for (var k in map) {
    entries.push({ name: k, count: map[k], percentage: total ? map[k] / total * 100 : 0 });
  }
  entries.sort(function (a, b) { return b.count - a.count || a.name.localeCompare(b.name); });
  return entries;
}

function topEntry_(map) {
  var keys = Object.keys(map);
  if (!keys.length) return null;
  var best = keys[0];
  keys.forEach(function (k) { if (map[k] > map[best]) best = k; });
  return { name: best, count: map[best] };
}

/** Top entry among rows that actually have a value (blanks are ignored). */
function topEntryNonEmpty_(rows, keyFn) {
  var map = {};
  rows.forEach(function (r) {
    var k = keyFn(r);
    if (k) map[k] = (map[k] || 0) + 1;
  });
  return topEntry_(map);
}

/** Top entry, flagging ties (e.g. several agents with the same case count). */
function topTies_(entries) {
  if (!entries.length) return null;
  var max = entries[0].count;
  var tied = entries.filter(function (e) { return e.count === max; }).map(function (e) { return e.name; });
  return { name: tied[0], count: max, tied: tied.length > 1, tiedWith: tied };
}

/** Distinct "Date of Data" values (yyyy-MM-dd), newest first. */
function availableDates_(rows) {
  var set = {};
  rows.forEach(function (r) {
    if (r.dateOfDataKey) set[r.dateOfDataKey] = true;
  });
  var dates = Object.keys(set);
  dates.sort();
  dates.reverse();
  return dates;
}

/** Filters rows by a "Date of Data" key (see getDashboardData). */
function filterRows_(rows, dateKey) {
  if (!dateKey || dateKey === FILTER_ALL) return rows;
  if (dateKey === FILTER_NO_DATE) {
    return rows.filter(function (r) { return r.dateOfDataKey === ''; });
  }
  return rows.filter(function (r) { return r.dateOfDataKey === dateKey; });
}

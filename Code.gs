/*************************************************************
 *  UNACADEMY RESULT PORTAL — BACKEND (Google Apps Script)
 *
 *  The Google Sheet IS the database. Backend team updates the
 *  sheet; this script only READS it. Nothing is ever written
 *  back except Ratings / Issues logs.
 *
 *  DEPLOY
 *    1. Open the result Spreadsheet
 *    2. Extensions > Apps Script > paste this as Code.gs
 *    3. Deploy > New deployment > Web app
 *         Execute as        : Me
 *         Who has access    : Anyone
 *    4. Copy the /exec URL into API_URL inside index.html
 *
 *  SHEET LAYOUT EXPECTED
 *    "Attendance"  Roll no | LEARNERS NAME | Batch |
 *                  [ Month | Total days | Present | Absent ] x N
 *
 *    Result tabs   (any tab name — JEE, NEET, Foundation, ...)
 *                  Roll No. | FullName | Center | BatchName |
 *                  [ Test Date | Type | <subjects...> | TOTAL | %AGE | RANK ] x N
 *
 *  Everything is detected from the HEADER ROW, so:
 *    - adding a new month           -> just add 4 columns
 *    - adding a new test            -> just add a Test Date block
 *    - adding a new centre / stream -> just add rows or a new tab
 *  ...none of it needs a code change.
 *
 *  ENDPOINTS
 *    GET  ?action=centres                 -> { centres: [...] }
 *    GET  ?action=lookup&roll=..&centre=.. -> { found, student, attendance, categories }
 *    GET  ?debug=1                        -> what the script actually sees
 *    POST { action:'submitRating', ... }
 *    POST { action:'submitIssue',  ... }
 *************************************************************/

var SUPPORT_EMAIL = 'con-sales.pune@unacademy.com';

/* Tabs that are NOT result tabs. Everything else is treated as a
   result/stream tab (JEE, NEET, Foundation, and anything added later). */
var NON_RESULT_TABS = ['attendance', 'issues', 'ratings', 'config', 'notes', 'readme'];

var ATTENDANCE_TAB = 'Attendance';
var CACHE_SECONDS = 300; // centre list cache

/* ======================================================================
   GET
   ====================================================================== */
function doGet(e) {
  try {
    var p = (e && e.parameter) || {};
    var ss = SpreadsheetApp.getActiveSpreadsheet();

    if (p.debug) return jsonOut(debugDump(ss));

    var action = String(p.action || '').trim();

    if (action === 'centres' || action === 'centers') {
      return jsonOut({ centres: getCentres(ss, p.refresh) });
    }

    // default action = lookup
    var roll = normRoll(p.roll);
    if (!roll) return jsonOut({ error: 'Roll number is required' });
    var centre = String(p.centre || p.center || '').trim();

    return jsonOut(lookup(ss, roll, centre));
  } catch (err) {
    return jsonOut({ error: 'Server error: ' + err.message });
  }
}

function lookup(ss, roll, centre) {
  var attendance = getAttendanceForRoll(ss.getSheetByName(ATTENDANCE_TAB), roll);
  var results = getResultsForRoll(ss, roll, centre);

  if (!attendance && !results.categories.length) {
    return { found: false };
  }

  // A roll can exist in Attendance but belong to another centre. If the
  // caller picked a centre and the results say otherwise, respect the sheet.
  var student = {
    name: results.name || (attendance && attendance.name) || '',
    roll: roll,
    batch: results.batch || (attendance && attendance.batch) || '',
    centre: results.centre || centre || ''
  };

  return {
    found: true,
    student: student,
    attendance: attendance ? attendance.data : null,
    categories: results.categories
  };
}

/* ======================================================================
   CENTRES  (for the dropdown)
   ====================================================================== */
function getCentres(ss, refresh) {
  var cache = CacheService.getScriptCache();
  if (!refresh) {
    var hit = cache.get('centres_v1');
    if (hit) {
      try { return JSON.parse(hit); } catch (ignore) {}
    }
  }

  var seen = {};
  var out = [];

  getResultSheets(ss).forEach(function (sheet) {
    var values = sheet.getDataRange().getValues();
    if (values.length < 2) return;
    var map = indexHeaders(values[0]);
    if (map.centre === -1) return;

    for (var r = 1; r < values.length; r++) {
      var c = String(values[r][map.centre] || '').trim();
      if (!c) continue;
      var key = c.toLowerCase();
      if (seen[key]) continue;
      seen[key] = true;
      out.push(c);
    }
  });

  out.sort(function (a, b) { return a.localeCompare(b); });
  cache.put('centres_v1', JSON.stringify(out), CACHE_SECONDS);
  return out;
}

function getResultSheets(ss) {
  return ss.getSheets().filter(function (sheet) {
    var name = sheet.getName().trim().toLowerCase();
    if (NON_RESULT_TABS.indexOf(name) !== -1) return false;
    if (sheet.getLastRow() < 1 || sheet.getLastColumn() < 1) return false;
    // must contain at least one "Test Date" column to be a result tab
    var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    return headers.some(function (h) { return isTestDateHeader(h); });
  });
}

/* ======================================================================
   RESULTS
   ====================================================================== */
function getResultsForRoll(ss, roll, centre) {
  var out = { name: '', centre: '', batch: '', categories: [] };
  var wantCentre = String(centre || '').trim().toLowerCase();

  getResultSheets(ss).forEach(function (sheet) {
    var values = sheet.getDataRange().getValues();
    if (values.length < 2) return;

    var headers = values[0];
    var map = indexHeaders(headers);
    var blocks = detectTestBlocks(headers);
    if (!blocks.length) return;

    for (var r = 1; r < values.length; r++) {
      var row = values[r];
      if (normRoll(row[map.roll === -1 ? 0 : map.roll]) !== roll) continue;

      var rowCentre = map.centre === -1 ? '' : String(row[map.centre] || '').trim();
      // If a centre was chosen, skip rows from other centres. Rows with a
      // blank centre are treated as belonging to whatever was asked for.
      if (wantCentre && rowCentre && rowCentre.toLowerCase() !== wantCentre) continue;

      var tests = [];
      var subjects = [];
      var subjectSeen = {};

      blocks.forEach(function (b) {
        var date = row[b.dateCol];
        if (isBlank(date)) return;

        var scores = {};
        var anyScore = false;
        b.subjects.forEach(function (s) {
          var v = numOrNull(row[s.col]);
          scores[s.name] = v;
          if (v !== null) anyScore = true;
          if (!subjectSeen[s.name]) { subjectSeen[s.name] = true; subjects.push(s.name); }
        });

        var type = String(row[b.typeCol] || '').trim();
        var total = b.totalCol === -1 ? null : numOrNull(row[b.totalCol]);
        var pct = b.pctCol === -1 ? null : numOrNull(row[b.pctCol]);
        var rank = b.rankCol === -1 ? null : numOrNull(row[b.rankCol]);

        // Skip phantom rows: a stray date with no type, no scores, no total.
        if (!type && !anyScore && total === null) return;

        tests.push({
          date: formatDate(date),
          type: type,
          scores: scores,
          total: total,
          pct: roundPct(pct),
          rank: rank
        });
      });

      if (!tests.length) continue;

      if (!out.name) out.name = String(row[map.name === -1 ? 1 : map.name] || '').trim();
      if (!out.centre && rowCentre) out.centre = rowCentre;
      if (!out.batch && map.batch !== -1) out.batch = String(row[map.batch] || '').trim();

      out.categories.push({
        key: sheet.getName().toLowerCase().replace(/[^a-z0-9]+/g, '_'),
        label: sheet.getName().trim(),
        subjects: subjects,
        tests: tests,
        summary: summarise(tests)
      });
      break; // one row per roll per tab
    }
  });

  return out;
}

/* A block starts at every column literally headed "Test Date" and runs
   until the next one. Inside it we locate Total / % / Rank by name, and
   whatever sits between "Type" and "Total" is the subject list. */
function detectTestBlocks(headers) {
  var starts = [];
  for (var c = 0; c < headers.length; c++) {
    if (isTestDateHeader(headers[c])) starts.push(c);
  }

  return starts.map(function (start, i) {
    var end = (i + 1 < starts.length) ? starts[i + 1] : headers.length;

    var totalCol = -1, pctCol = -1, rankCol = -1;
    for (var c = start + 1; c < end; c++) {
      var h = String(headers[c] || '').trim().toLowerCase();
      if (totalCol === -1 && h === 'total') totalCol = c;
      else if (pctCol === -1 && (h === '%age' || h === '%' || h.indexOf('percent') === 0 || h === 'pct')) pctCol = c;
      else if (rankCol === -1 && h.indexOf('rank') !== -1) rankCol = c;
    }

    var typeCol = start + 1;
    var subjEnd = totalCol !== -1 ? totalCol : end;
    var subjects = [];
    for (var s = typeCol + 1; s < subjEnd; s++) {
      var nm = String(headers[s] || '').trim();
      if (nm) subjects.push({ name: nm, col: s });
    }

    return {
      dateCol: start,
      typeCol: typeCol,
      subjects: subjects,
      totalCol: totalCol,
      pctCol: pctCol,
      rankCol: rankCol
    };
  });
}

function summarise(tests) {
  var totals = tests.map(function (t) { return t.total; }).filter(isNum);
  var pcts = tests.map(function (t) { return t.pct; }).filter(isNum);
  var ranked = tests.filter(function (t) { return isNum(t.rank); });
  var last = ranked.length ? ranked[ranked.length - 1] : null;
  var best = pcts.length ? Math.max.apply(null, pcts) : null;

  return {
    tests_count: tests.length,
    avg_total: totals.length ? Math.round(totals.reduce(add, 0) / totals.length) : null,
    avg_pct: pcts.length ? Math.round((pcts.reduce(add, 0) / pcts.length) * 10) / 10 : null,
    best_pct: best,
    latest_rank: last ? last.rank : null,
    latest_pct: last ? last.pct : null,
    best_rank: ranked.length ? Math.min.apply(null, ranked.map(function (t) { return t.rank; })) : null
  };
}

/* ======================================================================
   ATTENDANCE
   ====================================================================== */
function getAttendanceForRoll(sheet, roll) {
  if (!sheet) return null;
  var values = sheet.getDataRange().getValues();
  if (values.length < 2) return null;

  var headers = values[0];
  var blocks = detectMonthBlocks(headers);
  if (!blocks.length) return null;

  for (var r = 1; r < values.length; r++) {
    var row = values[r];
    if (normRoll(row[0]) !== roll) continue;

    var months = [];
    var totalDays = 0, totalPresent = 0, totalAbsent = 0;

    blocks.forEach(function (b) {
      var month = row[b.monthCol];
      if (isBlank(month)) return;

      var td = b.totalCol === -1 ? null : numOrNull(row[b.totalCol]);
      var pr = b.presentCol === -1 ? null : numOrNull(row[b.presentCol]);
      var ab = b.absentCol === -1 ? null : numOrNull(row[b.absentCol]);

      months.push({
        month: String(month).trim(),
        total_days: td,
        present: pr,
        absent: ab,
        pct: (td && td > 0 && pr !== null) ? Math.round((pr / td) * 1000) / 10 : null
      });

      if (td !== null) totalDays += td;
      if (pr !== null) totalPresent += pr;
      if (ab !== null) totalAbsent += ab;
    });

    if (!months.length) return null;

    return {
      name: String(row[1] || '').trim(),
      batch: String(row[2] || '').trim(),
      data: {
        months: months,
        totals: {
          total_days: totalDays,
          present: totalPresent,
          absent: totalAbsent,
          attendance_pct: totalDays > 0 ? Math.round((totalPresent / totalDays) * 1000) / 10 : null
        }
      }
    };
  }
  return null;
}

function detectMonthBlocks(headers) {
  var starts = [];
  for (var c = 0; c < headers.length; c++) {
    if (String(headers[c] || '').trim().toLowerCase() === 'month') starts.push(c);
  }

  return starts.map(function (start, i) {
    var end = (i + 1 < starts.length) ? starts[i + 1] : headers.length;
    var totalCol = -1, presentCol = -1, absentCol = -1;

    for (var c = start + 1; c < end; c++) {
      var h = String(headers[c] || '').trim().toLowerCase();
      if (totalCol === -1 && h.indexOf('total') !== -1) totalCol = c;
      else if (presentCol === -1 && h.indexOf('present') !== -1) presentCol = c;
      else if (absentCol === -1 && h.indexOf('absent') !== -1) absentCol = c;
    }

    return { monthCol: start, totalCol: totalCol, presentCol: presentCol, absentCol: absentCol };
  });
}

/* ======================================================================
   POST — RATINGS + ISSUES
   ====================================================================== */
function doPost(e) {
  try {
    var body = {};
    if (e && e.postData && e.postData.contents) body = JSON.parse(e.postData.contents);

    if (body.action === 'submitRating') return jsonOut(handleSubmitRating(body));
    if (body.action === 'submitIssue') return jsonOut(handleSubmitIssue(body));
    return jsonOut({ error: 'Unknown action' });
  } catch (err) {
    return jsonOut({ error: 'Server error: ' + err.message });
  }
}

function handleSubmitRating(body) {
  var roll = normRoll(body.roll);
  var rating = Number(body.rating);
  if (!roll) return { error: 'Roll number is required' };
  if (!rating || rating < 1 || rating > 5) return { error: 'Rating must be between 1 and 5' };

  getOrCreateSheet('Ratings', ['Timestamp', 'Roll No', 'Name', 'Centre', 'Rating'])
    .appendRow([new Date(), roll, String(body.name || ''), String(body.centre || ''), rating]);

  return { success: true };
}

/* Issue categories the portal offers. Anything else is stored as "Others"
   so the sheet never fills up with free text in the Category column. */
var ISSUE_CATEGORIES = [
  'Academic Issue',
  'Centre Facility Issue',
  'Unacademy App / SMS Issue',
  'Others'
];

/* Columns of the "Issues" tab. Each entry lists the header names that count
   as that column, so an Issues tab created by an older version of this
   script keeps working — "Center" and "Centre" both match, and a missing
   "Category" column is simply added on the end. */
var ISSUE_COLUMNS = [
  { role: 'timestamp', label: 'Timestamp', aliases: ['timestamp', 'date', 'datetime', 'submittedat', 'submittedon'] },
  { role: 'roll',      label: 'Roll No',   aliases: ['rollno', 'roll', 'rollnumber', 'studentid'] },
  { role: 'name',      label: 'Name',      aliases: ['name', 'studentname', 'fullname', 'learnersname'] },
  { role: 'batch',     label: 'Batch',     aliases: ['batch', 'batchname'] },
  { role: 'centre',    label: 'Centre',    aliases: ['centre', 'center'] },
  { role: 'category',  label: 'Category',  aliases: ['category', 'issuetype', 'type'] },
  { role: 'issue',     label: 'Issue',     aliases: ['issue', 'description', 'details', 'issuedescription'] }
];

function handleSubmitIssue(body) {
  var roll = normRoll(body.roll);
  var name = String(body.name || '').trim();
  var batch = String(body.batch || '').trim();
  var centre = String(body.centre || body.center || '').trim();
  var issue = String(body.issue || '').trim();

  var category = String(body.category || '').trim();
  if (ISSUE_CATEGORIES.indexOf(category) === -1) category = 'Others';

  if (!roll) return { error: 'Roll number is required' };
  if (!issue) return { error: 'Issue description is required' };

  var sheet = ensureIssuesSheet();
  appendByHeader(sheet, ISSUE_COLUMNS, {
    timestamp: new Date(),
    roll: roll,
    name: name,
    batch: batch,
    centre: centre,
    category: category,
    issue: issue
  });

  var subject = 'Result Portal — ' + category + ' — ' + name + ' (Roll ' + roll + ')';
  var message = 'A student raised an issue on the Unacademy Result Portal.\n\n' +
    'Category: ' + category + '\n' +
    'Name: ' + name + '\n' +
    'Roll No: ' + roll + '\n' +
    (batch ? 'Batch: ' + batch + '\n' : '') +
    (centre ? 'Centre: ' + centre + '\n' : '') +
    '\nIssue:\n' + issue + '\n\n' +
    'Submitted at: ' + new Date().toLocaleString();

  MailApp.sendEmail(SUPPORT_EMAIL, subject, message);
  return { success: true };
}

/* Always reuses the existing "Issues" tab — a second one is never created.
   Any column this script needs but the sheet does not have yet is appended
   to the header row, leaving existing rows untouched. */
function ensureIssuesSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Issues');

  if (!sheet) {
    sheet = ss.insertSheet('Issues');
    sheet.appendRow(ISSUE_COLUMNS.map(function (c) { return c.label; }));
    sheet.setFrozenRows(1);
    return sheet;
  }

  if (sheet.getLastRow() === 0) {
    sheet.appendRow(ISSUE_COLUMNS.map(function (c) { return c.label; }));
    sheet.setFrozenRows(1);
    return sheet;
  }

  var width = Math.max(1, sheet.getLastColumn());
  var headers = sheet.getRange(1, 1, 1, width).getValues()[0];
  var keys = headers.map(headerKey);

  ISSUE_COLUMNS.forEach(function (col) {
    var present = keys.some(function (k) { return col.aliases.indexOf(k) !== -1; });
    if (!present) {
      keys.push(headerKey(col.label));
      sheet.getRange(1, keys.length).setValue(col.label);
    }
  });

  return sheet;
}

/* Writes a row by matching the sheet's own header names, so the column
   order in the sheet can be anything. Unknown columns are left blank. */
function appendByHeader(sheet, columns, values) {
  var width = Math.max(1, sheet.getLastColumn());
  var keys = sheet.getRange(1, 1, 1, width).getValues()[0].map(headerKey);

  var row = keys.map(function (k) {
    for (var i = 0; i < columns.length; i++) {
      if (columns[i].aliases.indexOf(k) !== -1) {
        var v = values[columns[i].role];
        return (v === undefined || v === null) ? '' : v;
      }
    }
    return '';
  });

  sheet.appendRow(row);
}

function headerKey(h) {
  return String(h || '').toLowerCase().replace(/[^a-z0-9]/g, '');
}

function getOrCreateSheet(name, headers) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.appendRow(headers);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

/* ======================================================================
   DEBUG  — open the /exec URL with ?debug=1
   ====================================================================== */
function debugDump(ss) {
  var out = {
    allTabs: ss.getSheets().map(function (s) { return s.getName(); }),
    resultTabs: [],
    centres: getCentres(ss, true)
  };

  getResultSheets(ss).forEach(function (sheet) {
    var values = sheet.getDataRange().getValues();
    var headers = values[0];
    var blocks = detectTestBlocks(headers);
    out.resultTabs.push({
      tab: sheet.getName(),
      rows: values.length - 1,
      headerRow: headers,
      blocksFound: blocks.length,
      firstBlock: blocks[0] || null,
      subjectsInFirstBlock: blocks.length ? blocks[0].subjects.map(function (s) { return s.name; }) : [],
      sampleRoll: values[1] ? normRoll(values[1][0]) : null
    });
  });

  var att = ss.getSheetByName(ATTENDANCE_TAB);
  if (att) {
    var av = att.getDataRange().getValues();
    out.attendance = {
      foundTab: true,
      rows: av.length - 1,
      headerRow: av[0],
      monthBlocks: detectMonthBlocks(av[0]).length,
      sampleRoll: av[1] ? normRoll(av[1][0]) : null
    };
  } else {
    out.attendance = { foundTab: false, expectedTabName: ATTENDANCE_TAB };
  }

  return out;
}

/* ======================================================================
   HELPERS
   ====================================================================== */
function indexHeaders(headers) {
  var map = { roll: -1, name: -1, centre: -1, batch: -1 };
  for (var c = 0; c < headers.length; c++) {
    var h = String(headers[c] || '').replace(/\s+/g, ' ').trim().toLowerCase();
    if (map.roll === -1 && (h === 'roll no' || h === 'roll no.' || h === 'roll' || h === 'roll number')) map.roll = c;
    else if (map.name === -1 && (h === 'fullname' || h === 'full name' || h === 'name' || h === 'learners name')) map.name = c;
    else if (map.centre === -1 && (h === 'center' || h === 'centre')) map.centre = c;
    else if (map.batch === -1 && (h === 'batchname' || h === 'batch name' || h === 'batch')) map.batch = c;
  }
  return map;
}

function isTestDateHeader(h) {
  return String(h || '').replace(/\s+/g, ' ').trim().toLowerCase() === 'test date';
}

function isBlank(v) {
  return v === '' || v === null || v === undefined || (typeof v === 'string' && !v.trim());
}

function isNum(v) { return typeof v === 'number' && !isNaN(v); }
function add(a, b) { return a + b; }

/* Roll numbers land in the sheet as numbers, text, or scientific notation
   ("2.62006553E8"). Normalise every form to a plain comparable string. */
function normRoll(v) {
  if (v === null || v === undefined) return '';
  if (v instanceof Date) return '';

  var s = String(v).trim();
  if (!s) return '';

  if (/^-?\d+(\.\d+)?[eE][+-]?\d+$/.test(s) || typeof v === 'number') {
    var n = Number(s);
    if (!isNaN(n) && Math.abs(n - Math.round(n)) < 1e-6) return String(Math.round(n));
  }

  return s.replace(/\.0+$/, '').toUpperCase();
}

function numOrNull(v) {
  if (isBlank(v)) return null;
  var n = Number(String(v).trim());
  return isNaN(n) ? null : n;
}

function roundPct(v) {
  if (v === null) return null;
  return Math.round(v * 100) / 100;
}

function formatDate(v) {
  if (Object.prototype.toString.call(v) === '[object Date]') {
    return Utilities.formatDate(v, Session.getScriptTimeZone(), 'dd/MM/yyyy');
  }
  return String(v).trim();
}

function jsonOut(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

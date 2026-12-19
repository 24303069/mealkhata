/**
 * MealKhata — Household Meal Rate & Expense Tracker
 * Google Apps Script Backend (Bound to Google Sheets)
 *
 * Zero external hosting: Paste into Extensions -> Apps Script, run setupSpreadsheet() once,
 * then Deploy -> New deployment -> Web app (Execute as: Me, Who has access: Anyone).
 */

var SETTINGS_SHEET_NAME = 'Settings';
var ACTION_LOG_SHEET_NAME = 'ActionLog';
var SETTLEMENTS_SHEET_NAME = 'Settlements';
var SUMMARY_TITLE_ROW = 35;
var SUMMARY_KPI_ROW = 36;
var SUMMARY_HEADER_ROW = 37;
var SUMMARY_START_ROW = 38;
var MAX_SUMMARY_MEMBERS = 16; // Rows 38..53
var EXPENSE_TITLE_ROW = 55;
var EXPENSE_HEADER_ROW = 56;
var EXPENSE_START_ROW = 57;

var DEFAULT_TIMEZONE = 'Asia/Dhaka';
var DEFAULT_CURRENCY = '৳';
var DEFAULT_STINT_DAYS = 5;

/**
 * Serves the Web App UI (or JSON health check when ?ping=1 is passed).
 */
function doGet(e) {
  ensureInitialized_();
  if (e && e.parameter && e.parameter.ping === '1') {
    return jsonOutput_({ ok: true, service: 'MealKhata' });
  }
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('MealKhata — Household Meal Tracker')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * JSON API endpoint for the standalone GitHub Pages PWA.
 * Accepts text/plain POST body: { "action": "apiLogin", "args": [...] }
 * Using text/plain avoids CORS OPTIONS preflight while Apps Script returns Access-Control-Allow-Origin: *.
 */
function doPost(e) {
  try {
    ensureInitialized_();
    var raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    var body = JSON.parse(raw);
    var action = String(body.action || '');
    var args = Array.isArray(body.args) ? body.args : [];
    var result = dispatchApiAction_(action, args);
    return jsonOutput_({ ok: true, data: result });
  } catch (err) {
    return jsonOutput_({ ok: false, error: err && err.message ? err.message : String(err) });
  }
}

function jsonOutput_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function dispatchApiAction_(action, args) {
  var handlers = {
    apiGetBootstrap: apiGetBootstrap,
    apiLogin: apiLogin,
    apiGetMonthData: apiGetMonthData,
    apiSetMeal: apiSetMeal,
    apiMarkAllMeal: apiMarkAllMeal,
    apiAddExpense: apiAddExpense,
    apiDeleteExpense: apiDeleteExpense,
    apiUpdateStints: apiUpdateStints,
    apiCreateMonth: apiCreateMonth,
    apiSaveMember: apiSaveMember,
    apiGetMembersAdmin: apiGetMembersAdmin,
    apiGetActionLog: apiGetActionLog,
    apiToggleMonthLock: apiToggleMonthLock,
    apiToggleTransferPaid: apiToggleTransferPaid,
    apiChangeMyPin: apiChangeMyPin
  };
  var fn = handlers[action];
  if (!fn) {
    throw new Error('Unknown API action: ' + action);
  }
  return fn.apply(null, args);
}

/**
 * One-click initializer: run this once from the Apps Script editor (or automatically on first load).
 * Creates the Settings tab and the current month's tab if they don't exist.
 */
function setupSpreadsheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var settingsSheet = ss.getSheetByName(SETTINGS_SHEET_NAME);

  var nowMonth = getCurrentMonthKey_(DEFAULT_TIMEZONE);

  if (!settingsSheet) {
    settingsSheet = ss.insertSheet(SETTINGS_SHEET_NAME);
    // Remove default Sheet1 if it's empty and we just created Settings
    var defaultSheet = ss.getSheetByName('Sheet1');
    if (defaultSheet && defaultSheet.getLastRow() === 0 && ss.getSheets().length > 1) {
      ss.deleteSheet(defaultSheet);
    }

    settingsSheet.getRange('A1:D1').setValues([['Name', 'PIN', 'Role', 'Active']]);
    var sampleMembers = [
      ['Member A', '1111', 'Manager', true],
      ['Member B', '2222', 'Member', true],
      ['Member C', '3333', 'Member', true],
      ['Member D', '4444', 'Member', true],
      ['Member E', '5555', 'Member', true],
      ['Member F', '6666', 'Member', true]
    ];
    settingsSheet.getRange(2, 1, sampleMembers.length, 4).setValues(sampleMembers);
    settingsSheet.getRange('B2:B20').setNumberFormat('@'); // Keep leading zeros in PINs

    settingsSheet.getRange('F1:G1').setValues([['Config Key', 'Value']]);
    settingsSheet.getRange('F2:G5').setValues([
      ['Timezone', DEFAULT_TIMEZONE],
      ['Currency', DEFAULT_CURRENCY],
      ['StintDays', DEFAULT_STINT_DAYS],
      ['ActiveMonth', nowMonth]
    ]);
    settingsSheet.getRange('G5').setNumberFormat('@');

    // Clean visual formatting for Settings
    settingsSheet.getRange('A1:D1').setBackground('#133B34').setFontColor('#FFFFFF').setFontWeight('bold');
    settingsSheet.getRange('F1:G1').setBackground('#133B34').setFontColor('#FFFFFF').setFontWeight('bold');
    settingsSheet.setFrozenRows(1);
    settingsSheet.autoResizeColumns(1, 7);
  }

  var config = readConfig_(ss);
  var activeMonth = config.ActiveMonth || nowMonth;
  if (!ss.getSheetByName(activeMonth)) {
    createMonthSheetInternal_(ss, activeMonth, config);
  }

  return { ok: true, activeMonth: activeMonth };
}

/**
 * One-click Demo Seeder: run from the Apps Script toolbar (select seedDecemberDemoData -> Run).
 * Populates realistic December (2026-12) meals, bazaar expenses, and Action Log entries
 * using your REAL active housemates from Settings, while keeping 2027-01 as a clean slate.
 */
function seedDecemberDemoData() {
  ensureInitialized_();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var config = readConfig_(ss);
  var tz = config.Timezone || DEFAULT_TIMEZONE;
  var members = readMembers_(ss).filter(function(m) { return m.active; });
  if (members.length === 0) {
    throw new Error('No active members found in Settings.');
  }

  var demoMonth = '2026-12';
  var existingDemo = ss.getSheetByName(demoMonth);
  if (existingDemo) {
    ss.deleteSheet(existingDemo);
  }

  // Create fresh 2026-12 tab with real member columns and live formulas
  var sheet = createMonthSheetInternal_(ss, demoMonth, config);
  var memberNames = members.map(function(m) { return m.name; });
  var stintDays = Number(config.StintDays) || Math.max(5, Math.floor(30 / memberNames.length));

  // Assign rotating cooks across all 31 days of December
  var cookValues = [];
  for (var d = 1; d <= 31; d++) {
    cookValues.push([memberNames[Math.floor((d - 1) / stintDays) % memberNames.length]]);
  }
  sheet.getRange(3, 3, 31, 1).setValues(cookValues);

  // Seed realistic Lunch & Dinner counts for Days 1..18 (leave Days 19..31 at 0 for live demo)
  var mealGrid = [];
  for (var day = 1; day <= 18; day++) {
    var rowVals = [];
    for (var m = 0; m < memberNames.length; m++) {
      // Realistic pattern: mostly 1, occasional 0 (ate out), occasional 2 (guest meal)
      var lunch = ((day + m * 2) % 7 === 0) ? 0 : (((day === 12 && m === 0) || (day === 16 && m === 1)) ? 2 : 1);
      var dinner = ((day * 3 + m) % 11 === 0) ? 0 : ((day === 14 && m === (memberNames.length - 1)) ? 2 : 1);
      rowVals.push(lunch, dinner);
    }
    mealGrid.push(rowVals);
  }
  sheet.getRange(3, 4, 18, memberNames.length * 2).setValues(mealGrid);

  // Seed realistic bazaar expenses in Taka across the first 4 cooks
  var sampleExpenses = [
    { date: '2026-12-03', idx: 0, amount: 2850, note: 'Rice 10kg, soybean oil, onions, spices' },
    { date: '2026-12-05', idx: 0, amount: 2350, note: 'Broiler chicken, eggs, potatoes, veggies' },
    { date: '2026-12-09', idx: 1 % memberNames.length, amount: 4900, note: 'Stint 2 bazaar (rui fish, lentils, veggies)' },
    { date: '2026-12-14', idx: 2 % memberNames.length, amount: 5150, note: 'Stint 3 bazaar (beef, chicken, rice, oil)' },
    { date: '2026-12-18', idx: 3 % memberNames.length, amount: 2450, note: 'Stint 4 bazaar so far (fish, eggs, greens)' }
  ];
  var expRows = [];
  for (var e = 0; e < sampleExpenses.length; e++) {
    var item = sampleExpenses[e];
    var payer = memberNames[item.idx];
    expRows.push(['EXP-DEMO' + (e + 1), item.date, payer, item.amount, item.note, payer]);
  }
  sheet.getRange(EXPENSE_START_ROW, 1, expRows.length, 6).setValues(expRows);
  sheet.getRange(EXPENSE_START_ROW, 2, expRows.length, 1).setNumberFormat('@');
  sheet.getRange(EXPENSE_START_ROW, 4, expRows.length, 1).setNumberFormat('#,##0.##');

  // Seed realistic Action Log entries for 2026-12 so Action Log looks alive during demo
  var logSheet = ensureActionLogSheet_(ss);
  var demoLogs = [
    ['2026-12-05 19:15:00', demoMonth, memberNames[0], 'Manager', 'Expenses', memberNames[0] + ' added ৳2350 expense for ' + memberNames[0], '2026-12-05 · Broiler chicken, eggs, potatoes, veggies'],
    ['2026-12-09 20:30:00', demoMonth, memberNames[1 % memberNames.length], 'Member', 'Expenses', memberNames[1 % memberNames.length] + ' added ৳4900 expense for ' + memberNames[1 % memberNames.length], '2026-12-09 · Stint 2 bazaar (rui fish, lentils, veggies)'],
    ['2026-12-12 11:20:00', demoMonth, memberNames[0], 'Manager', 'Meals', memberNames[0] + ' set own Lunch on 2026-12-12: 1 → 2', 'Day 12 · ' + memberNames[0] + ' · Lunch (1 → 2, guest meal)'],
    ['2026-12-14 21:05:00', demoMonth, memberNames[2 % memberNames.length], 'Member', 'Expenses', memberNames[2 % memberNames.length] + ' added ৳5150 expense for ' + memberNames[2 % memberNames.length], '2026-12-14 · Stint 3 bazaar (beef, chicken, rice, oil)'],
    ['2026-12-17 19:40:00', demoMonth, memberNames[3 % memberNames.length], 'Member', 'Meals', memberNames[3 % memberNames.length] + " set everyone's Dinner = 1 on 2026-12-17", 'Day 17 · All ' + memberNames.length + ' members · Dinner = 1'],
    ['2026-12-18 10:15:00', demoMonth, memberNames[3 % memberNames.length], 'Member', 'Expenses', memberNames[3 % memberNames.length] + ' added ৳2450 expense for ' + memberNames[3 % memberNames.length], '2026-12-18 · Stint 4 bazaar so far (fish, eggs, greens)']
  ];
  var logStartRow = logSheet.getLastRow() + 1;
  logSheet.getRange(logStartRow, 1, demoLogs.length, 7).setValues(demoLogs);
  logSheet.getRange(logStartRow, 1, demoLogs.length, 2).setNumberFormat('@');

  // Ensure 2027-01 exists as a clean slate (never overwrites if you already created it)
  if (!ss.getSheetByName('2027-01')) {
    createMonthSheetInternal_(ss, '2027-01', config);
  }

  // Point ActiveMonth to 2026-12 so the demo opens immediately (switch to 2027-01 anytime!)
  writeConfigValue_(ss, 'ActiveMonth', demoMonth);
  SpreadsheetApp.flush();

  return { ok: true, seededMonth: demoMonth, cleanSlateMonth: '2027-01', members: memberNames };
}

/**
 * Optional cleanup helper: removes the 2026-12 demo tab & its ActionLog rows and switches ActiveMonth to 2027-01.
 */
function clearDecemberDemoData() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var demoSheet = ss.getSheetByName('2026-12');
  if (demoSheet) ss.deleteSheet(demoSheet);

  var logSheet = ss.getSheetByName(ACTION_LOG_SHEET_NAME);
  if (logSheet && logSheet.getLastRow() >= 2) {
    var vals = logSheet.getRange(2, 2, logSheet.getLastRow() - 1, 1).getValues();
    for (var i = vals.length - 1; i >= 0; i--) {
      if (String(vals[i][0]).trim() === '2026-12') {
        logSheet.deleteRow(i + 2);
      }
    }
  }

  var config = readConfig_(ss);
  if (!ss.getSheetByName('2027-01')) {
    createMonthSheetInternal_(ss, '2027-01', config);
  }
  writeConfigValue_(ss, 'ActiveMonth', '2027-01');
  SpreadsheetApp.flush();
  return { ok: true, activeMonth: '2027-01' };
}

/* ============================================================================
 * PUBLIC API (Called from Index.html via google.script.run)
 * ========================================================================== */

/**
 * Returns public bootstrap info (member names without PINs, available months, today's date).
 */
function apiGetBootstrap() {
  ensureInitialized_();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var config = readConfig_(ss);
  var members = readMembers_(ss);
  var tz = config.Timezone || DEFAULT_TIMEZONE;
  var months = listMonthSheets_(ss);
  var activeMonth = config.ActiveMonth && months.indexOf(String(config.ActiveMonth)) >= 0
    ? String(config.ActiveMonth)
    : (months[0] || getCurrentMonthKey_(tz));

  return {
    ok: true,
    members: members.filter(function(m) { return m.active; }).map(function(m) {
      return { name: m.name, role: m.role };
    }),
    months: months,
    activeMonth: activeMonth,
    today: getTodayStr_(tz),
    currency: config.Currency || DEFAULT_CURRENCY,
    timezone: tz,
    stintDays: Number(config.StintDays) || DEFAULT_STINT_DAYS
  };
}

/**
 * Authenticates a housemate by Name + 4-digit PIN.
 */
function apiLogin(name, pin) {
  ensureInitialized_();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var members = readMembers_(ss);
  var cleanName = String(name || '').trim();
  var cleanPin = String(pin || '').trim();

  for (var i = 0; i < members.length; i++) {
    if (members[i].name === cleanName && members[i].active) {
      if (String(members[i].pin) === cleanPin) {
        return {
          ok: true,
          user: { name: members[i].name, role: members[i].role },
          bootstrap: apiGetBootstrap()
        };
      }
      return { ok: false, error: 'Incorrect PIN. Please try again.' };
    }
  }
  return { ok: false, error: 'Member not found or inactive.' };
}

/**
 * Returns complete data for a month: meals, cook stints, expenses, live summary, and settlement plan.
 */
function apiGetMonthData(monthKey, auth) {
  ensureInitialized_();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var user = verifyAuth_(ss, auth);
  var config = readConfig_(ss);
  var tz = config.Timezone || DEFAULT_TIMEZONE;
  var months = listMonthSheets_(ss);
  var key = monthKey ? sanitizeMonthKey_(monthKey) : (config.ActiveMonth || months[0] || getCurrentMonthKey_(tz));

  var sheet = ss.getSheetByName(key);
  if (!sheet && months.length > 0) {
    key = months[0];
    sheet = ss.getSheetByName(key);
  }
  if (!sheet) {
    throw new Error('Month sheet "' + key + '" does not exist.');
  }

  return buildMonthPayload_(ss, sheet, key, user, config, tz);
}

/**
 * Updates a single member's Lunch or Dinner count for a specific day.
 */
function apiSetMeal(monthKey, day, targetMember, mealType, count, auth) {
  var lock = LockService.getDocumentLock();
  lock.waitLock(15000);
  try {
    ensureInitialized_();
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var user = verifyAuth_(ss, auth);
    var config = readConfig_(ss);
    var tz = config.Timezone || DEFAULT_TIMEZONE;
    var key = sanitizeMonthKey_(monthKey);
    var sheet = ss.getSheetByName(key);
    if (!sheet) throw new Error('Month sheet not found: ' + key);
    assertMonthOpen_(sheet, key);

    var dayNum = Number(day);
    var daysInMonth = getDaysInMonth_(key);
    if (isNaN(dayNum) || dayNum < 1 || dayNum > daysInMonth) {
      throw new Error('Invalid day: ' + day);
    }

    var safeCount = Math.max(0, Math.min(20, Math.floor(Number(count) || 0)));
    var typeKey = String(mealType || '').toUpperCase();
    if (typeKey !== 'L' && typeKey !== 'D') {
      throw new Error('Invalid meal type. Expected L or D.');
    }

    var row = 2 + dayNum;
    var dayDateStr = formatDayDate_(key, dayNum);
    var dayCook = String(sheet.getRange(row, 3).getValue() || '').trim();
    var todayStr = getTodayStr_(tz);

    var perm = canEditMeal_(user, targetMember, dayDateStr, todayStr, dayCook);
    if (!perm.allowed) {
      throw new Error(perm.reason);
    }

    var colMap = getMonthMemberColumns_(sheet);
    var memberCols = colMap[targetMember];
    if (!memberCols) {
      throw new Error('Member "' + targetMember + '" is not in sheet ' + key);
    }

    var targetCol = typeKey === 'L' ? memberCols.lCol : memberCols.dCol;
    var prevCount = Number(sheet.getRange(row, targetCol).getValue()) || 0;
    sheet.getRange(row, targetCol).setValue(safeCount);
    if (prevCount !== safeCount) {
      var mealLabel = typeKey === 'L' ? 'Lunch' : 'Dinner';
      var whoTarget = targetMember === user.name ? 'own' : (targetMember + "'s");
      appendActionLog_(
        ss, tz, key, user, 'Meals',
        user.name + ' set ' + whoTarget + ' ' + mealLabel + ' on ' + dayDateStr + ': ' + prevCount + ' → ' + safeCount,
        'Day ' + dayNum + ' · ' + targetMember + ' · ' + mealLabel + ' (' + prevCount + ' → ' + safeCount + ')'
      );
    }
    SpreadsheetApp.flush();

    return buildMonthPayload_(ss, sheet, key, user, config, tz);
  } finally {
    lock.releaseLock();
  }
}

/**
 * Cook or Manager 1-tap shortcut: sets every member's Lunch or Dinner for a day to `count` (0 or 1).
 */
function apiMarkAllMeal(monthKey, day, mealType, count, auth) {
  var lock = LockService.getDocumentLock();
  lock.waitLock(15000);
  try {
    ensureInitialized_();
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var user = verifyAuth_(ss, auth);
    var config = readConfig_(ss);
    var tz = config.Timezone || DEFAULT_TIMEZONE;
    var key = sanitizeMonthKey_(monthKey);
    var sheet = ss.getSheetByName(key);
    if (!sheet) throw new Error('Month sheet not found: ' + key);
    assertMonthOpen_(sheet, key);

    var dayNum = Number(day);
    var daysInMonth = getDaysInMonth_(key);
    if (isNaN(dayNum) || dayNum < 1 || dayNum > daysInMonth) {
      throw new Error('Invalid day: ' + day);
    }

    var safeCount = Math.max(0, Math.min(10, Math.floor(Number(count) || 0)));
    var typeKey = String(mealType || '').toUpperCase();
    if (typeKey !== 'L' && typeKey !== 'D') {
      throw new Error('Invalid meal type. Expected L or D.');
    }

    var row = 2 + dayNum;
    var dayDateStr = formatDayDate_(key, dayNum);
    var dayCook = String(sheet.getRange(row, 3).getValue() || '').trim();
    if (user.role !== 'Manager' && dayCook !== user.name) {
      throw new Error('Only the assigned Cook (' + (dayCook || 'unassigned') + ') or Manager can mark everyone.');
    }

    var colMap = getMonthMemberColumns_(sheet);
    var memberNames = Object.keys(colMap);
    for (var i = 0; i < memberNames.length; i++) {
      var cols = colMap[memberNames[i]];
      var col = typeKey === 'L' ? cols.lCol : cols.dCol;
      sheet.getRange(row, col).setValue(safeCount);
    }
    var batchLabel = typeKey === 'L' ? 'Lunch' : 'Dinner';
    appendActionLog_(
      ss, tz, key, user, 'Meals',
      user.name + ' set everyone\'s ' + batchLabel + ' = ' + safeCount + ' on ' + dayDateStr,
      'Day ' + dayNum + ' · All ' + memberNames.length + ' members · ' + batchLabel + ' = ' + safeCount
    );
    SpreadsheetApp.flush();

    return buildMonthPayload_(ss, sheet, key, user, config, tz);
  } finally {
    lock.releaseLock();
  }
}

/**
 * Adds a grocery / bazaar expense entry to the month's Expense Log.
 */
function apiAddExpense(monthKey, expense, auth) {
  var lock = LockService.getDocumentLock();
  lock.waitLock(15000);
  try {
    ensureInitialized_();
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var user = verifyAuth_(ss, auth);
    var config = readConfig_(ss);
    var tz = config.Timezone || DEFAULT_TIMEZONE;
    var key = sanitizeMonthKey_(monthKey);
    var sheet = ss.getSheetByName(key);
    if (!sheet) throw new Error('Month sheet not found: ' + key);
    assertMonthOpen_(sheet, key);

    var amount = Number(expense.amount);
    if (isNaN(amount) || amount <= 0) {
      throw new Error('Please enter a valid amount greater than 0.');
    }

    var memberName = String(expense.member || user.name).trim();
    var note = String(expense.note || '').trim().slice(0, 140);
    var dateStr = String(expense.date || getTodayStr_(tz)).trim();

    var colMap = getMonthMemberColumns_(sheet);
    if (!colMap[memberName]) {
      throw new Error('Member "' + memberName + '" is not in this month sheet.');
    }

    var cleanAmt = Math.round(amount * 100) / 100;
    var nextRow = findNextExpenseRow_(sheet);
    var expId = 'EXP-' + new Date().getTime().toString(36).toUpperCase();
    sheet.getRange(nextRow, 1, 1, 6).setValues([[expId, dateStr, memberName, cleanAmt, note, user.name]]);
    sheet.getRange(nextRow, 2).setNumberFormat('@');
    sheet.getRange(nextRow, 4).setNumberFormat('#,##0.##');
    var curr = config.Currency || DEFAULT_CURRENCY;
    appendActionLog_(
      ss, tz, key, user, 'Expenses',
      user.name + ' added ' + curr + cleanAmt + ' expense for ' + memberName,
      dateStr + (note ? ' · ' + note : '')
    );
    SpreadsheetApp.flush();

    return buildMonthPayload_(ss, sheet, key, user, config, tz);
  } finally {
    lock.releaseLock();
  }
}

/**
 * Deletes an expense entry (allowed for the person who added it, the member it belongs to, or Manager).
 */
function apiDeleteExpense(monthKey, expenseId, auth) {
  var lock = LockService.getDocumentLock();
  lock.waitLock(15000);
  try {
    ensureInitialized_();
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var user = verifyAuth_(ss, auth);
    var config = readConfig_(ss);
    var tz = config.Timezone || DEFAULT_TIMEZONE;
    var key = sanitizeMonthKey_(monthKey);
    var sheet = ss.getSheetByName(key);
    if (!sheet) throw new Error('Month sheet not found: ' + key);
    assertMonthOpen_(sheet, key);

    var lastRow = Math.max(sheet.getLastRow(), EXPENSE_START_ROW);
    var numRows = lastRow - EXPENSE_START_ROW + 1;
    var values = sheet.getRange(EXPENSE_START_ROW, 1, numRows, 6).getValues();

    var foundRow = -1;
    var delInfo = null;
    for (var i = 0; i < values.length; i++) {
      if (String(values[i][0]) === String(expenseId)) {
        var rowMember = String(values[i][2]);
        var rowAddedBy = String(values[i][5]);
        if (user.role !== 'Manager' && rowMember !== user.name && rowAddedBy !== user.name) {
          throw new Error('You can only delete your own expense entries.');
        }
        foundRow = EXPENSE_START_ROW + i;
        delInfo = {
          date: String(values[i][1] || ''),
          member: rowMember,
          amount: Number(values[i][3]) || 0,
          note: String(values[i][4] || '')
        };
        break;
      }
    }

    if (foundRow === -1) {
      throw new Error('Expense entry not found.');
    }

    sheet.deleteRow(foundRow);
    var curr = config.Currency || DEFAULT_CURRENCY;
    appendActionLog_(
      ss, tz, key, user, 'Expenses',
      user.name + ' deleted ' + curr + delInfo.amount + ' expense for ' + delInfo.member,
      delInfo.date + (delInfo.note ? ' · ' + delInfo.note : '')
    );
    SpreadsheetApp.flush();

    return buildMonthPayload_(ss, sheet, key, user, config, tz);
  } finally {
    lock.releaseLock();
  }
}

/**
 * Manager-only: Updates the Cook Stint schedule for a range of days or auto-generates equal stints.
 */
function apiUpdateStints(monthKey, payload, auth) {
  var lock = LockService.getDocumentLock();
  lock.waitLock(15000);
  try {
    ensureInitialized_();
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var user = verifyAuth_(ss, auth);
    if (user.role !== 'Manager') {
      throw new Error('Only a Manager can update the Cook Stint schedule.');
    }

    var config = readConfig_(ss);
    var tz = config.Timezone || DEFAULT_TIMEZONE;
    var key = sanitizeMonthKey_(monthKey);
    var sheet = ss.getSheetByName(key);
    if (!sheet) throw new Error('Month sheet not found: ' + key);
    assertMonthOpen_(sheet, key);

    var daysInMonth = getDaysInMonth_(key);

    if (payload && payload.mode === 'auto') {
      var stintDays = Math.max(1, Math.min(31, Number(payload.stintDays) || Number(config.StintDays) || DEFAULT_STINT_DAYS));
      var activeMembers = Object.keys(getMonthMemberColumns_(sheet));
      if (activeMembers.length === 0) throw new Error('No members in this month.');
      var cookValues = [];
      for (var d = 1; d <= daysInMonth; d++) {
        var idx = Math.floor((d - 1) / stintDays) % activeMembers.length;
        cookValues.push([activeMembers[idx]]);
      }
      sheet.getRange(3, 3, daysInMonth, 1).setValues(cookValues);
      appendActionLog_(
        ss, tz, key, user, 'Admin',
        user.name + ' auto-rotated ' + stintDays + '-day cook stints for ' + key,
        activeMembers.length + ' members · ' + daysInMonth + ' days'
      );
    } else {
      var startDay = Math.max(1, Math.min(daysInMonth, Number(payload.startDay)));
      var endDay = Math.max(startDay, Math.min(daysInMonth, Number(payload.endDay)));
      var cookName = String(payload.cook || '').trim();
      var rangeValues = [];
      for (var day = startDay; day <= endDay; day++) {
        rangeValues.push([cookName]);
      }
      sheet.getRange(2 + startDay, 3, endDay - startDay + 1, 1).setValues(rangeValues);
      appendActionLog_(
        ss, tz, key, user, 'Admin',
        user.name + ' assigned Cook Days ' + startDay + '–' + endDay + ' to ' + cookName,
        key + ' · ' + (endDay - startDay + 1) + ' days'
      );
    }

    SpreadsheetApp.flush();
    return buildMonthPayload_(ss, sheet, key, user, config, tz);
  } finally {
    lock.releaseLock();
  }
}

/**
 * Manager-only: Creates a new YYYY-MM tab and sets it as the active month.
 */
function apiCreateMonth(monthKey, auth) {
  var lock = LockService.getDocumentLock();
  lock.waitLock(15000);
  try {
    ensureInitialized_();
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var user = verifyAuth_(ss, auth);
    if (user.role !== 'Manager') {
      throw new Error('Only a Manager can start a new month.');
    }

    var key = sanitizeMonthKey_(monthKey);
    if (ss.getSheetByName(key)) {
      throw new Error('Month "' + key + '" already exists.');
    }

    var config = readConfig_(ss);
    var tz = config.Timezone || DEFAULT_TIMEZONE;
    createMonthSheetInternal_(ss, key, config);
    writeConfigValue_(ss, 'ActiveMonth', key);
    appendActionLog_(ss, tz, key, user, 'Admin', user.name + ' created month tab ' + key, 'Set as active month');
    SpreadsheetApp.flush();

    return {
      ok: true,
      monthKey: key,
      months: listMonthSheets_(ss)
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Manager-only: Add or update a member in Settings (and optionally add them to the current month sheet).
 */
function apiSaveMember(payload, auth) {
  var lock = LockService.getDocumentLock();
  lock.waitLock(15000);
  try {
    ensureInitialized_();
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var user = verifyAuth_(ss, auth);
    if (user.role !== 'Manager') {
      throw new Error('Only a Manager can manage members.');
    }

    var config = readConfig_(ss);
    var tz = config.Timezone || DEFAULT_TIMEZONE;
    var settingsSheet = ss.getSheetByName(SETTINGS_SHEET_NAME);
    var name = String(payload.name || '').trim();
    var pin = String(payload.pin || '').trim();
    var role = payload.role === 'Manager' ? 'Manager' : 'Member';
    var active = payload.active !== false;

    if (!name) throw new Error('Member name is required.');
    if (!/^\d{4}$/.test(pin)) throw new Error('PIN must be exactly 4 digits.');

    var members = readMembers_(ss);
    var existingIdx = -1;
    for (var i = 0; i < members.length; i++) {
      if (members[i].name.toLowerCase() === name.toLowerCase()) {
        existingIdx = i;
        break;
      }
    }

    var logMonth = payload.monthKey || config.ActiveMonth || getCurrentMonthKey_(tz);
    if (existingIdx >= 0) {
      var rowNum = existingIdx + 2;
      settingsSheet.getRange(rowNum, 1, 1, 4).setValues([[name, pin, role, active]]);
      settingsSheet.getRange(rowNum, 2).setNumberFormat('@');
      appendActionLog_(ss, tz, logMonth, user, 'Admin', user.name + ' updated member ' + name, role + ' · ' + (active ? 'Active' : 'Inactive'));
    } else {
      if (members.length >= MAX_SUMMARY_MEMBERS) {
        throw new Error('Maximum of ' + MAX_SUMMARY_MEMBERS + ' members supported.');
      }
      var newRow = members.length + 2;
      settingsSheet.getRange(newRow, 1, 1, 4).setValues([[name, pin, role, active]]);
      settingsSheet.getRange(newRow, 2).setNumberFormat('@');

      // Also add this new member to the currently viewed month sheet if provided
      if (payload.monthKey) {
        var monthSheet = ss.getSheetByName(sanitizeMonthKey_(payload.monthKey));
        if (monthSheet) {
          addMemberColumnsToMonthSheet_(monthSheet, name);
        }
      }
      appendActionLog_(ss, tz, logMonth, user, 'Admin', user.name + ' added member ' + name, role + ' · ' + (active ? 'Active' : 'Inactive'));
    }

    SpreadsheetApp.flush();
    return {
      ok: true,
      members: readMembers_(ss).map(function(m) {
        return { name: m.name, pin: m.pin, role: m.role, active: m.active };
      })
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Manager-only: Returns full member list (including PINs and inactive members) for the Manage tab.
 */
function apiGetMembersAdmin(auth) {
  ensureInitialized_();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var user = verifyAuth_(ss, auth);
  if (user.role !== 'Manager') {
    throw new Error('Only a Manager can view member PINs.');
  }
  return {
    ok: true,
    members: readMembers_(ss)
  };
}

/**
 * Returns Action Log entries (filtered by monthKey, or all months if monthKey === 'ALL'), newest first.
 */
function apiGetActionLog(monthKey, auth) {
  ensureInitialized_();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  verifyAuth_(ss, auth);
  var sheet = ensureActionLogSheet_(ss);
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return { ok: true, entries: [] };
  }

  var values = sheet.getRange(2, 1, lastRow - 1, 7).getValues();
  var filterMonth = String(monthKey || 'ALL').trim();
  var entries = [];
  for (var i = values.length - 1; i >= 0; i--) {
    var row = values[i];
    var ts = String(row[0] || '').trim();
    if (!ts) continue;
    var mKey = String(row[1] || '').trim();
    if (filterMonth !== 'ALL' && mKey !== filterMonth) continue;
    entries.push({
      timestamp: ts,
      monthKey: mKey,
      actor: String(row[2] || '').trim(),
      role: String(row[3] || '').trim(),
      category: String(row[4] || '').trim(),
      summary: String(row[5] || '').trim(),
      details: String(row[6] || '').trim()
    });
    if (entries.length >= 250) break;
  }

  return { ok: true, entries: entries };
}

function ensureActionLogSheet_(ss) {
  var sheet = ss.getSheetByName(ACTION_LOG_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(ACTION_LOG_SHEET_NAME);
    sheet.getRange('A1:G1').setValues([['Timestamp', 'Month', 'Actor', 'Role', 'Category', 'Summary', 'Details']]);
    sheet.getRange('A1:G1').setBackground('#133B34').setFontColor('#FFFFFF').setFontWeight('bold');
    sheet.setFrozenRows(1);
    sheet.autoResizeColumns(1, 7);
  }
  return sheet;
}

function appendActionLog_(ss, tz, monthKey, user, category, summary, details) {
  try {
    var sheet = ensureActionLogSheet_(ss);
    var ts = Utilities.formatDate(new Date(), tz || DEFAULT_TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
    var nextRow = sheet.getLastRow() + 1;
    sheet.getRange(nextRow, 1, 1, 7).setValues([[
      ts,
      String(monthKey || ''),
      user ? user.name : 'System',
      user ? user.role : '',
      String(category || 'General'),
      String(summary || ''),
      String(details || '')
    ]]);
    sheet.getRange(nextRow, 1, 1, 2).setNumberFormat('@');
  } catch (_) {
    // Never block primary user mutation if log append fails
  }
}

/**
 * Manager-only: Locks or reopens a month tab (stored in cell G35 as 'LOCKED' or 'OPEN').
 */
function apiToggleMonthLock(monthKey, locked, auth) {
  var lock = LockService.getDocumentLock();
  lock.waitLock(15000);
  try {
    ensureInitialized_();
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var user = verifyAuth_(ss, auth);
    if (user.role !== 'Manager') {
      throw new Error('Only a Manager can close or reopen a month.');
    }
    var config = readConfig_(ss);
    var tz = config.Timezone || DEFAULT_TIMEZONE;
    var key = sanitizeMonthKey_(monthKey);
    var sheet = ss.getSheetByName(key);
    if (!sheet) throw new Error('Month sheet not found: ' + key);

    var isLocked = locked === true;
    sheet.getRange(SUMMARY_TITLE_ROW, 7).setValue(isLocked ? 'LOCKED' : 'OPEN');
    appendActionLog_(
      ss, tz, key, user, 'Admin',
      user.name + (isLocked ? ' closed and locked month ' : ' reopened month ') + key,
      isLocked ? 'Meal, expense, and stint edits locked' : 'Edits unlocked'
    );
    SpreadsheetApp.flush();

    return buildMonthPayload_(ss, sheet, key, user, config, tz);
  } finally {
    lock.releaseLock();
  }
}

/**
 * Marks a settlement transfer as Paid or Unpaid (allowed for Manager, Payer, or Receiver).
 */
function apiToggleTransferPaid(monthKey, transfer, paid, auth) {
  var lock = LockService.getDocumentLock();
  lock.waitLock(15000);
  try {
    ensureInitialized_();
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var user = verifyAuth_(ss, auth);
    var config = readConfig_(ss);
    var tz = config.Timezone || DEFAULT_TIMEZONE;
    var key = sanitizeMonthKey_(monthKey);
    var sheet = ss.getSheetByName(key);
    if (!sheet) throw new Error('Month sheet not found: ' + key);

    var fromName = String((transfer && transfer.from) || '').trim();
    var toName = String((transfer && transfer.to) || '').trim();
    var amount = Math.round((Number(transfer && transfer.amount) || 0) * 100) / 100;
    if (!fromName || !toName) throw new Error('Invalid transfer details.');

    if (user.role !== 'Manager' && user.name !== fromName && user.name !== toName) {
      throw new Error('Only ' + fromName + ', ' + toName + ', or a Manager can update this settlement.');
    }

    var transferKey = fromName + '->' + toName;
    var sSheet = ensureSettlementsSheet_(ss);
    var lastRow = sSheet.getLastRow();
    var existingRow = -1;
    if (lastRow >= 2) {
      var vals = sSheet.getRange(2, 1, lastRow - 1, 2).getValues();
      for (var i = 0; i < vals.length; i++) {
        if (String(vals[i][0]).trim() === key && String(vals[i][1]).trim() === transferKey) {
          existingRow = i + 2;
          break;
        }
      }
    }

    var curr = config.Currency || DEFAULT_CURRENCY;
    if (paid === true) {
      var ts = Utilities.formatDate(new Date(), tz || DEFAULT_TIMEZONE, 'yyyy-MM-dd HH:mm');
      var rowData = [[key, transferKey, fromName, toName, amount, user.name, ts]];
      if (existingRow >= 2) {
        sSheet.getRange(existingRow, 1, 1, 7).setValues(rowData);
      } else {
        var nextRow = sSheet.getLastRow() + 1;
        sSheet.getRange(nextRow, 1, 1, 7).setValues(rowData);
        sSheet.getRange(nextRow, 1).setNumberFormat('@');
        sSheet.getRange(nextRow, 7).setNumberFormat('@');
      }
      appendActionLog_(
        ss, tz, key, user, 'Expenses',
        user.name + ' marked ' + fromName + ' → ' + toName + ' (' + curr + amount + ') as Paid',
        key + ' settlement confirmed'
      );
    } else {
      if (existingRow >= 2) {
        sSheet.deleteRow(existingRow);
      }
      appendActionLog_(
        ss, tz, key, user, 'Expenses',
        user.name + ' marked ' + fromName + ' → ' + toName + ' (' + curr + amount + ') as Unpaid',
        key + ' settlement reopened'
      );
    }

    SpreadsheetApp.flush();
    return buildMonthPayload_(ss, sheet, key, user, config, tz);
  } finally {
    lock.releaseLock();
  }
}

/**
 * Allows any signed-in housemate to update their own 4-digit PIN.
 */
function apiChangeMyPin(newPin, auth) {
  var lock = LockService.getDocumentLock();
  lock.waitLock(15000);
  try {
    ensureInitialized_();
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var user = verifyAuth_(ss, auth);
    var cleanNewPin = String(newPin || '').trim();
    if (!/^\d{4}$/.test(cleanNewPin)) {
      throw new Error('New PIN must be exactly 4 digits.');
    }

    var settingsSheet = ss.getSheetByName(SETTINGS_SHEET_NAME);
    var members = readMembers_(ss);
    var foundIdx = -1;
    for (var i = 0; i < members.length; i++) {
      if (members[i].name === user.name) {
        foundIdx = i;
        break;
      }
    }
    if (foundIdx < 0) throw new Error('Member not found.');

    settingsSheet.getRange(foundIdx + 2, 2).setNumberFormat('@').setValue(cleanNewPin);
    var config = readConfig_(ss);
    var tz = config.Timezone || DEFAULT_TIMEZONE;
    var activeMonth = config.ActiveMonth || getCurrentMonthKey_(tz);
    appendActionLog_(ss, tz, activeMonth, user, 'Admin', user.name + ' changed their 4-digit PIN', 'Self-service PIN update');
    SpreadsheetApp.flush();

    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

function isMonthLocked_(sheet) {
  var val = String(sheet.getRange(SUMMARY_TITLE_ROW, 7).getValue() || '').trim().toUpperCase();
  return val === 'LOCKED';
}

function assertMonthOpen_(sheet, monthKey) {
  if (isMonthLocked_(sheet)) {
    throw new Error('Month ' + monthKey + ' is closed and locked. A Manager must reopen it from Summary to make changes.');
  }
}

function ensureSettlementsSheet_(ss) {
  var sheet = ss.getSheetByName(SETTLEMENTS_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SETTLEMENTS_SHEET_NAME);
    sheet.getRange('A1:G1').setValues([['Month', 'TransferKey', 'From', 'To', 'Amount', 'PaidBy', 'PaidAt']]);
    sheet.getRange('A1:G1').setBackground('#133B34').setFontColor('#FFFFFF').setFontWeight('bold');
    sheet.setFrozenRows(1);
    sheet.autoResizeColumns(1, 7);
  }
  return sheet;
}

function readPaidTransfers_(ss, monthKey) {
  var map = {};
  var sheet = ss.getSheetByName(SETTLEMENTS_SHEET_NAME);
  if (!sheet) return map;
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return map;
  var vals = sheet.getRange(2, 1, lastRow - 1, 7).getValues();
  for (var i = 0; i < vals.length; i++) {
    if (String(vals[i][0]).trim() !== String(monthKey)) continue;
    var tKey = String(vals[i][1] || '').trim();
    if (!tKey) continue;
    map[tKey] = {
      paidBy: String(vals[i][5] || '').trim(),
      paidAt: String(vals[i][6] || '').trim()
    };
  }
  return map;
}

/* ============================================================================
 * INTERNAL HELPERS
 * ========================================================================== */

function ensureInitialized_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss.getSheetByName(SETTINGS_SHEET_NAME)) {
    setupSpreadsheet();
  }
}

function readConfig_(ss) {
  var sheet = ss.getSheetByName(SETTINGS_SHEET_NAME);
  var values = sheet.getRange('F2:G10').getValues();
  var cfg = {};
  for (var i = 0; i < values.length; i++) {
    var k = String(values[i][0] || '').trim();
    if (k) cfg[k] = values[i][1];
  }
  return cfg;
}

function writeConfigValue_(ss, key, value) {
  var sheet = ss.getSheetByName(SETTINGS_SHEET_NAME);
  var values = sheet.getRange('F2:G10').getValues();
  for (var i = 0; i < values.length; i++) {
    if (String(values[i][0] || '').trim() === key) {
      sheet.getRange(i + 2, 7).setNumberFormat('@').setValue(String(value));
      return;
    }
  }
}

function readMembers_(ss) {
  var sheet = ss.getSheetByName(SETTINGS_SHEET_NAME);
  var lastRow = Math.max(2, sheet.getLastRow());
  var values = sheet.getRange(2, 1, lastRow - 1, 4).getValues();
  var members = [];
  for (var i = 0; i < values.length; i++) {
    var name = String(values[i][0] || '').trim();
    if (!name) continue;
    members.push({
      name: name,
      pin: String(values[i][1] || '').trim(),
      role: String(values[i][2] || 'Member').trim() === 'Manager' ? 'Manager' : 'Member',
      active: values[i][3] === true || String(values[i][3]).toUpperCase() === 'TRUE'
    });
  }
  return members;
}

function verifyAuth_(ss, auth) {
  if (!auth || !auth.name || !auth.pin) {
    throw new Error('Authentication required. Please sign in.');
  }
  var members = readMembers_(ss);
  for (var i = 0; i < members.length; i++) {
    if (members[i].name === String(auth.name).trim() &&
        String(members[i].pin) === String(auth.pin).trim() &&
        members[i].active) {
      return { name: members[i].name, role: members[i].role };
    }
  }
  throw new Error('Invalid session or PIN changed. Please sign in again.');
}

function listMonthSheets_(ss) {
  var sheets = ss.getSheets();
  var months = [];
  for (var i = 0; i < sheets.length; i++) {
    var n = sheets[i].getName();
    if (/^\d{4}-\d{2}$/.test(n)) {
      months.push(n);
    }
  }
  months.sort().reverse();
  return months;
}

function sanitizeMonthKey_(key) {
  var s = String(key || '').trim();
  if (!/^\d{4}-\d{2}$/.test(s)) {
    throw new Error('Invalid month format. Expected YYYY-MM (e.g. 2026-12).');
  }
  return s;
}

function getCurrentMonthKey_(tz) {
  return Utilities.formatDate(new Date(), tz || DEFAULT_TIMEZONE, 'yyyy-MM');
}

function getTodayStr_(tz) {
  return Utilities.formatDate(new Date(), tz || DEFAULT_TIMEZONE, 'yyyy-MM-dd');
}

function getDaysInMonth_(monthKey) {
  var parts = monthKey.split('-');
  var year = Number(parts[0]);
  var month = Number(parts[1]);
  return new Date(year, month, 0).getDate();
}

function formatDayDate_(monthKey, dayNum) {
  return monthKey + '-' + (dayNum < 10 ? '0' + dayNum : String(dayNum));
}

function colToLetter_(col) {
  var temp = '';
  var letter = '';
  while (col > 0) {
    temp = (col - 1) % 26;
    letter = String.fromCharCode(temp + 65) + letter;
    col = (col - temp - 1) / 26;
  }
  return letter;
}

/**
 * Permission rule:
 * - Manager: can edit anyone on any day.
 * - Assigned Cook for that day: can edit anyone on that day (including past days in their stint).
 * - Regular Member: can edit only their own meals, and only for Today or Future days.
 */
function canEditMeal_(user, targetMember, dayDateStr, todayDateStr, dayCookName) {
  if (user.role === 'Manager') {
    return { allowed: true };
  }
  if (dayCookName && dayCookName === user.name) {
    return { allowed: true };
  }
  if (targetMember !== user.name) {
    return { allowed: false, reason: 'Only the Cook on duty (' + (dayCookName || 'unassigned') + ') or Manager can edit another member\'s meals.' };
  }
  if (dayDateStr < todayDateStr) {
    return { allowed: false, reason: 'Past days are locked. Ask that stint\'s Cook (' + (dayCookName || 'Manager') + ') or Manager to update it.' };
  }
  return { allowed: true };
}

/**
 * Creates a formatted, formula-driven monthly sheet (YYYY-MM).
 */
function createMonthSheetInternal_(ss, monthKey, config) {
  var sheet = ss.insertSheet(monthKey);
  var members = readMembers_(ss).filter(function(m) { return m.active; });
  var stintDays = Number(config.StintDays) || DEFAULT_STINT_DAYS;
  var daysInMonth = getDaysInMonth_(monthKey);

  // Title banner
  var totalCols = 3 + members.length * 2 + 1;
  sheet.getRange(1, 1).setValue('MealKhata — ' + monthKey);
  sheet.getRange(1, 1, 1, totalCols).merge()
    .setBackground('#133B34').setFontColor('#FFFFFF').setFontWeight('bold').setFontSize(12);

  // Meal Matrix headers (Row 2)
  var headers = ['Day', 'Date', 'Cook'];
  for (var i = 0; i < members.length; i++) {
    headers.push(members[i].name + ' (L)');
    headers.push(members[i].name + ' (D)');
  }
  headers.push('Daily Total');
  sheet.getRange(2, 1, 1, headers.length).setValues([headers])
    .setBackground('#E8F0ED').setFontWeight('bold').setHorizontalAlignment('center');

  // Meal Matrix rows (Rows 3..2+daysInMonth)
  var matrixRows = [];
  var firstMealColLetter = colToLetter_(4);
  var lastMealColLetter = colToLetter_(3 + members.length * 2);

  for (var d = 1; d <= daysInMonth; d++) {
    var rowNum = 2 + d;
    var cookName = members.length > 0 ? members[Math.floor((d - 1) / stintDays) % members.length].name : '';
    var row = [d, formatDayDate_(monthKey, d), cookName];
    for (var m = 0; m < members.length; m++) {
      row.push(0, 0);
    }
    if (members.length > 0) {
      row.push('=SUM(' + firstMealColLetter + rowNum + ':' + lastMealColLetter + rowNum + ')');
    } else {
      row.push(0);
    }
    matrixRows.push(row);
  }
  sheet.getRange(3, 1, daysInMonth, headers.length).setValues(matrixRows);
  sheet.getRange(3, 2, daysInMonth, 1).setNumberFormat('@');
  sheet.getRange(3, 4, daysInMonth, members.length * 2 + 1).setHorizontalAlignment('center');

  // Rebuild Summary formulas
  writeSummarySection_(sheet, members.map(function(m) { return m.name; }), daysInMonth);

  // Expense Log section (Row 55+)
  sheet.getRange(EXPENSE_TITLE_ROW, 1, 1, 6).merge()
    .setValue('EXPENSE LOG')
    .setBackground('#133B34').setFontColor('#FFFFFF').setFontWeight('bold');
  sheet.getRange(EXPENSE_HEADER_ROW, 1, 1, 6)
    .setValues([['Expense ID', 'Date', 'Member', 'Amount (৳)', 'Note', 'Added By']])
    .setBackground('#E8F0ED').setFontWeight('bold');

  sheet.setFrozenRows(2);
  sheet.autoResizeColumns(1, Math.max(6, headers.length));
  return sheet;
}

/**
 * Writes the live Google Sheets formula Summary & Settlement section (Rows 35..53).
 */
function writeSummarySection_(sheet, memberNames, daysInMonth) {
  var lastDayRow = 2 + daysInMonth;
  var totalColIdx = 4 + memberNames.length * 2;
  var totalColLetter = colToLetter_(totalColIdx);

  // Clear existing summary rows
  sheet.getRange(SUMMARY_TITLE_ROW, 1, MAX_SUMMARY_MEMBERS + 4, 6).clearContent();

  sheet.getRange(SUMMARY_TITLE_ROW, 1, 1, 6).merge()
    .setValue('MONTHLY SUMMARY & SETTLEMENT')
    .setBackground('#133B34').setFontColor('#FFFFFF').setFontWeight('bold');

  // Row 36: KPIs
  sheet.getRange(SUMMARY_KPI_ROW, 1, 1, 6).setValues([[
    'Total Meals',
    '=SUM(' + totalColLetter + '3:' + totalColLetter + lastDayRow + ')',
    'Total Spent (৳)',
    '=SUM(D' + EXPENSE_START_ROW + ':D500)',
    'Meal Rate (৳/meal)',
    '=IF(B' + SUMMARY_KPI_ROW + '>0, D' + SUMMARY_KPI_ROW + '/B' + SUMMARY_KPI_ROW + ', 0)'
  ]]);
  sheet.getRange(SUMMARY_KPI_ROW, 1).setFontWeight('bold');
  sheet.getRange(SUMMARY_KPI_ROW, 3).setFontWeight('bold');
  sheet.getRange(SUMMARY_KPI_ROW, 5).setFontWeight('bold');
  sheet.getRange(SUMMARY_KPI_ROW, 4).setNumberFormat('#,##0.00');
  sheet.getRange(SUMMARY_KPI_ROW, 6).setNumberFormat('#,##0.00');

  // Row 37: Per-member table headers
  sheet.getRange(SUMMARY_HEADER_ROW, 1, 1, 6)
    .setValues([['Member', 'Total Meals', 'Meal Cost (৳)', 'Total Spent (৳)', 'Net Balance (৳)', 'Status']])
    .setBackground('#E8F0ED').setFontWeight('bold');

  // Rows 38..: Per-member formulas
  var summaryRows = [];
  for (var i = 0; i < memberNames.length; i++) {
    var rowNum = SUMMARY_START_ROW + i;
    var lLetter = colToLetter_(4 + i * 2);
    var dLetter = colToLetter_(5 + i * 2);
    summaryRows.push([
      memberNames[i],
      '=SUM(' + lLetter + '3:' + dLetter + lastDayRow + ')',
      '=B' + rowNum + '*$F$' + SUMMARY_KPI_ROW,
      '=SUMIF($C$' + EXPENSE_START_ROW + ':$C$500, A' + rowNum + ', $D$' + EXPENSE_START_ROW + ':$D$500)',
      '=D' + rowNum + '-C' + rowNum,
      '=IF(E' + rowNum + '>0.5, "Owed", IF(E' + rowNum + '<-0.5, "Owes", "Settled"))'
    ]);
  }
  if (summaryRows.length > 0) {
    sheet.getRange(SUMMARY_START_ROW, 1, summaryRows.length, 6).setValues(summaryRows);
    sheet.getRange(SUMMARY_START_ROW, 3, summaryRows.length, 3).setNumberFormat('#,##0.00');
  }
}

/**
 * Adds a newly registered member's (L) and (D) columns into an existing month sheet.
 */
function addMemberColumnsToMonthSheet_(sheet, memberName) {
  var colMap = getMonthMemberColumns_(sheet);
  if (colMap[memberName]) return;

  var existingMembers = Object.keys(colMap);
  var insertAtCol = 4 + existingMembers.length * 2; // Right before Daily Total
  sheet.insertColumnsBefore(insertAtCol, 2);

  sheet.getRange(2, insertAtCol, 1, 2).setValues([[memberName + ' (L)', memberName + ' (D)']])
    .setBackground('#E8F0ED').setFontWeight('bold').setHorizontalAlignment('center');

  var daysInMonth = getDaysInMonth_(sheet.getName());
  var zeros = [];
  for (var d = 0; d < daysInMonth; d++) zeros.push([0, 0]);
  sheet.getRange(3, insertAtCol, daysInMonth, 2).setValues(zeros).setHorizontalAlignment('center');

  // Update Daily Total formulas
  var newTotalCol = insertAtCol + 2;
  var firstLetter = colToLetter_(4);
  var lastLetter = colToLetter_(insertAtCol + 1);
  var formulas = [];
  for (var day = 1; day <= daysInMonth; day++) {
    formulas.push(['=SUM(' + firstLetter + (2 + day) + ':' + lastLetter + (2 + day) + ')']);
  }
  sheet.getRange(3, newTotalCol, daysInMonth, 1).setFormulas(formulas);

  existingMembers.push(memberName);
  writeSummarySection_(sheet, existingMembers, daysInMonth);
}

/**
 * Parses Row 2 headers of a month sheet to map each member name to their L and D column indices.
 */
function getMonthMemberColumns_(sheet) {
  var lastCol = sheet.getLastColumn();
  if (lastCol < 4) return {};
  var headers = sheet.getRange(2, 1, 1, lastCol).getValues()[0];
  var map = {};
  for (var c = 3; c < headers.length; c++) {
    var h = String(headers[c] || '').trim();
    if (h === 'Daily Total' || !h) continue;
    var matchL = h.match(/^(.+)\s+\(L\)$/);
    var matchD = h.match(/^(.+)\s+\(D\)$/);
    if (matchL) {
      var nameL = matchL[1].trim();
      if (!map[nameL]) map[nameL] = {};
      map[nameL].lCol = c + 1;
    } else if (matchD) {
      var nameD = matchD[1].trim();
      if (!map[nameD]) map[nameD] = {};
      map[nameD].dCol = c + 1;
    }
  }
  return map;
}

function findNextExpenseRow_(sheet) {
  var lastRow = sheet.getLastRow();
  if (lastRow < EXPENSE_START_ROW) return EXPENSE_START_ROW;
  var ids = sheet.getRange(EXPENSE_START_ROW, 1, lastRow - EXPENSE_START_ROW + 1, 1).getValues();
  for (var i = ids.length - 1; i >= 0; i--) {
    if (String(ids[i][0] || '').trim() !== '') {
      return EXPENSE_START_ROW + i + 1;
    }
  }
  return EXPENSE_START_ROW;
}

/**
 * Reads all month data and computes summary + minimum-transfer settlement plan.
 */
function buildMonthPayload_(ss, sheet, monthKey, user, config, tz) {
  var daysInMonth = getDaysInMonth_(monthKey);
  var todayStr = getTodayStr_(tz);
  var colMap = getMonthMemberColumns_(sheet);
  var memberNames = Object.keys(colMap);
  var lastCol = sheet.getLastColumn();

  var matrixValues = sheet.getRange(3, 1, daysInMonth, lastCol).getValues();
  var mealTotalsByMember = {};
  for (var m = 0; m < memberNames.length; m++) {
    mealTotalsByMember[memberNames[m]] = 0;
  }

  var days = [];
  var grandTotalMeals = 0;

  for (var d = 0; d < daysInMonth; d++) {
    var row = matrixValues[d];
    var dayNum = d + 1;
    var dateStr = formatDayDate_(monthKey, dayNum);
    var cook = String(row[2] || '').trim();
    var dayMeals = {};
    var dayTotal = 0;

    for (var j = 0; j < memberNames.length; j++) {
      var mName = memberNames[j];
      var cols = colMap[mName];
      var lVal = Math.max(0, Number(row[cols.lCol - 1]) || 0);
      var dVal = Math.max(0, Number(row[cols.dCol - 1]) || 0);
      dayMeals[mName] = { l: lVal, d: dVal };
      mealTotalsByMember[mName] += (lVal + dVal);
      dayTotal += (lVal + dVal);
    }

    grandTotalMeals += dayTotal;
    days.push({
      day: dayNum,
      date: dateStr,
      cook: cook,
      total: dayTotal,
      meals: dayMeals
    });
  }

  // Read expenses
  var expenses = [];
  var spentByMember = {};
  for (var k = 0; k < memberNames.length; k++) {
    spentByMember[memberNames[k]] = 0;
  }
  var grandTotalSpent = 0;

  var sheetLastRow = sheet.getLastRow();
  if (sheetLastRow >= EXPENSE_START_ROW) {
    var expValues = sheet.getRange(EXPENSE_START_ROW, 1, sheetLastRow - EXPENSE_START_ROW + 1, 6).getValues();
    for (var e = 0; e < expValues.length; e++) {
      var expId = String(expValues[e][0] || '').trim();
      if (!expId) continue;
      var expDate = String(expValues[e][1] || '').trim();
      var expMember = String(expValues[e][2] || '').trim();
      var expAmount = Number(expValues[e][3]) || 0;
      var expNote = String(expValues[e][4] || '').trim();
      var expAddedBy = String(expValues[e][5] || '').trim();

      expenses.push({
        id: expId,
        date: expDate,
        member: expMember,
        amount: expAmount,
        note: expNote,
        addedBy: expAddedBy
      });

      if (spentByMember[expMember] === undefined) spentByMember[expMember] = 0;
      spentByMember[expMember] += expAmount;
      grandTotalSpent += expAmount;
    }
  }

  // Compute summary & transfers
  var calc = computeSummaryAndSettlement_(memberNames, mealTotalsByMember, spentByMember);

  return {
    ok: true,
    monthKey: monthKey,
    daysInMonth: daysInMonth,
    today: todayStr,
    currency: config.Currency || DEFAULT_CURRENCY,
    stintDays: Number(config.StintDays) || DEFAULT_STINT_DAYS,
    months: listMonthSheets_(ss),
    isLocked: isMonthLocked_(sheet),
    paidTransfers: readPaidTransfers_(ss, monthKey),
    user: user,
    members: memberNames,
    days: days,
    expenses: expenses.reverse(), // Most recent first
    summary: calc.summary,
    transfers: calc.transfers
  };
}

/**
 * Pure settlement math: meal rate, individual balances, and greedy minimum transfers.
 */
function computeSummaryAndSettlement_(memberNames, mealTotalsByMember, spentByMember) {
  var totalMeals = 0;
  var totalSpent = 0;

  for (var i = 0; i < memberNames.length; i++) {
    totalMeals += Number(mealTotalsByMember[memberNames[i]] || 0);
    totalSpent += Number(spentByMember[memberNames[i]] || 0);
  }

  var mealRate = totalMeals > 0 ? (totalSpent / totalMeals) : 0;
  var rows = [];
  var creditors = [];
  var debtors = [];

  for (var j = 0; j < memberNames.length; j++) {
    var name = memberNames[j];
    var meals = Number(mealTotalsByMember[name] || 0);
    var spent = Math.round(Number(spentByMember[name] || 0) * 100) / 100;
    var cost = Math.round((meals * mealRate) * 100) / 100;
    var net = Math.round((spent - cost) * 100) / 100;
    var status = net > 0.5 ? 'Owed' : (net < -0.5 ? 'Owes' : 'Settled');

    rows.push({
      name: name,
      meals: meals,
      cost: cost,
      spent: spent,
      net: net,
      status: status
    });

    if (net > 0.5) {
      creditors.push({ name: name, amount: net });
    } else if (net < -0.5) {
      debtors.push({ name: name, amount: -net });
    }
  }

  creditors.sort(function(a, b) { return b.amount - a.amount; });
  debtors.sort(function(a, b) { return b.amount - a.amount; });

  // Hub-and-spoke Mess Manager settlement:
  // 1) Manager collects from everyone who owes (kind: 'collect', from -> 'Mess')
  // 2) Manager pays forward to everyone who is owed (kind: 'payout', 'Mess' -> to)
  var transfers = [];
  for (var di = 0; di < debtors.length; di++) {
    transfers.push({
      kind: 'collect',
      from: debtors[di].name,
      to: 'Mess',
      amount: Math.round(debtors[di].amount * 100) / 100
    });
  }
  for (var ci = 0; ci < creditors.length; ci++) {
    transfers.push({
      kind: 'payout',
      from: 'Mess',
      to: creditors[ci].name,
      amount: Math.round(creditors[ci].amount * 100) / 100
    });
  }

  return {
    summary: {
      totalMeals: totalMeals,
      totalSpent: Math.round(totalSpent * 100) / 100,
      mealRate: Math.round(mealRate * 100) / 100,
      members: rows
    },
    transfers: transfers
  };
}

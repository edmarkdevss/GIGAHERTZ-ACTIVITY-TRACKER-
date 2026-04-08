// ╔══════════════════════════════════════════════════════════════════╗
// ║        GIGAHERTZ TIME TRACKER — Google Apps Script               ║
// ║        v6.0 - Container-Bound Script (Direct google.script.run)  ║
// ╠══════════════════════════════════════════════════════════════════╣
// ║  SETUP STEPS:                                                    ║
// ║  1. Replace SPREADSHEET_ID with your Google Sheet ID            ║
// ║  2. Run initializeAllSheets() once from the editor              ║
// ║  3. Open index.html in the Sheet - functions auto-accessible    ║
// ║     via google.script.run from the HTML Service                 ║
// ║  NO DEPLOYMENT NEEDED - This script is attached to the Sheet!   ║
// ╚══════════════════════════════════════════════════════════════════╝

const SPREADSHEET_ID = '1z75QwcAFGF5SkktCpiTygQAVIPh8cn9P1U5cxoEiW6w';

// ─────────────────────────────────────────────
// 1. SHEET SCHEMAS
//    ActivityLog now has 14 columns to match
//    the richer events sent by ActivityTracker.
// ─────────────────────────────────────────────
const SHEET_SCHEMAS = {
  Users: [
    'empId', 'firstName', 'lastName', 'password', 'dept', 'bio', 'createdAt'
  ],
  Tasks: [
    'id', 'empId', 'taskName', 'date', 'startTime', 'endTime', 'durationMinutes',
    'source', 'remarks', 'createdAt'
  ],
  ActivityLog: [
    'timestamp', 'empId', 'dept', 'action', 'details', 'page', 'element',
    'duration', 'userAgent', 'sessionId', 'status'
  ],
  DeptChanges: [
    'empId', 'oldDept', 'newDept', 'changedAt', 'changedBy'
  ]
};

// ─────────────────────────────────────────────
// 2. HELPER FUNCTIONS
// ─────────────────────────────────────────────
function normalizeSpreadsheetId(idOrUrl) {
  const raw = String(idOrUrl || '').trim();
  if (!raw) throw new Error('SPREADSHEET_ID is empty. Paste your Google Sheet ID.');
  const m  = raw.match(/\/spreadsheets\/d\/([a-zA-Z0-9-_]+)/);
  const id = m ? m[1] : raw;
  if (/^AKfycb/i.test(id)) {
    throw new Error(
      'SPREADSHEET_ID looks like a Web App ID (AKfycb...). ' +
      'Paste the Sheet ID from https://docs.google.com/spreadsheets/d/1HAeGE_XfjkbSeHp6nz6ukgZ-glDRwg04RBHyT_mVFxU/... instead.'
    );
  }
  return id;
}

function getSpreadsheet() {
  return SpreadsheetApp.openById(normalizeSpreadsheetId(SPREADSHEET_ID));
}

function getSheet(name) {
  const ss    = getSpreadsheet();
  let   sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    const headers = SHEET_SCHEMAS[name];
    if (headers && headers.length > 0) {
      sheet.appendRow(headers);
      const hRange = sheet.getRange(1, 1, 1, headers.length);
      hRange.setBackground('#1a3a6e')
            .setFontColor('#ffffff')
            .setFontWeight('bold')
            .setFontSize(10);
      sheet.setFrozenRows(1);
      // Auto-resize columns for readability
      sheet.autoResizeColumns(1, headers.length);
    }
  }
  return sheet;
}

function uid()     { return Utilities.getUuid(); }
function ts()      { return new Date().toISOString(); }
function todayStr(){ return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd"); }

function allRows(sheet) {
  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) return [];
  const headers = data[0];
  const tz = Session.getScriptTimeZone();
  return data.slice(1).map(row => {
    const obj = {};
    headers.forEach((h, i) => { 
      let val = row[i];
      // FIX: Convert Date objects to YYYY-MM-DD strings for frontend compatibility
      if (val instanceof Date) {
        val = Utilities.formatDate(val, tz, "yyyy-MM-dd");
      }
      obj[h] = val; 
    });
    return obj;
  });
}

// ─────────────────────────────────────────────
// 3. HTTP ENTRY POINTS
// ─────────────────────────────────────────────

// ── DIAGNOSTIC: Test if connection is working ──
function testConnection(data) {
  return {
    success: true,
    message: 'Connection successful! GAS is reachable.',
    timestamp: ts(),
    receivedData: data,
    spreadsheetId: SPREADSHEET_ID,
    sheetsCount: Object.keys(SHEET_SCHEMAS).length
  };
}

function doPost(e) {
  try {
    const data   = JSON.parse(e.postData.contents);
    const action = data.action;
    let   result;

    // ── DIAGNOSTIC: Log all incoming requests ──
    Logger.log('[doPost] Action: ' + action + ' | Data: ' + JSON.stringify(data).slice(0, 100));

    switch (action) {
      // ── Diagnostic ──────────────────────────────────────
      case 'testConnection':     result = testConnection(data);     break;
      case 'getDiagnosticReport': result = getDiagnosticReport();   break;
      case 'testSync':           result = testSync(data);          break;
      
      // ── Auth & Profile ──────────────────────────────────────
      case 'register':           result = registerUser(data);   break;
      case 'login':              result = loginUser(data);      break;
      case 'logout':             result = logoutUser(data);     break;
      case 'updatePhoto':        result = updatePhoto(data);    break;
      case 'updateBio':          result = updateBio(data);      break;

      // ── Tasks & Timer ───────────────────────────────────────
      case 'getTasks':           result = getTasks(data);       break;
      case 'addTask':            result = addTask(data);        break;
      case 'updateTaskRemark':   result = updateTaskRemark(data); break;
      case 'timerStart':         result = timerStart(data);     break;
      case 'timerStop':          result = timerStop(data);      break;

      // ── Activity Logging ────────────────────────────────────
      case 'logActivity':        result = logActivity(data);    break;
      case 'batchLog':           result = batchLogActivities(data); break; // ← NEW

      // ── Admin / Read ────────────────────────────────────────
      case 'getAllUsers':         result = getAllUsers();         break;
      case 'getAllTasks':         result = { success:true, tasks: allRows(getSheet('Tasks')) }; break;
      case 'getActivityLog':     result = getActivityLog(data); break;
      case 'getDashboardStats':  result = getDashboardStats();  break;
      case 'getUserStats':       result = getUserStats(data);   break;

      // ── Department ──────────────────────────────────────────
      case 'changeDept':         result = changeDept(data);     break;
      case 'getDeptChanges':     result = getDeptChanges(data); break;

      default:
        result = { success:false, error:'Unknown action: ' + action };
    }
    return respond(result);
  } catch (err) {
    return respond({ success:false, error: err.message });
  }
}

function doGet(e) {
  if (!e.parameter || !e.parameter.action) {
    return HtmlService.createHtmlOutputFromFile('index')
      .setTitle('Gigahertz — Time Tracker')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }
  return respond({ success:true, message:'Gigahertz API v5.0 Online', ts:ts() });
}

function respond(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

// ─────────────────────────────────────────────
// 4. AUTH & PROFILE
// ─────────────────────────────────────────────
function registerUser(data) {
  // When called from google.script.run, data is passed as an object
  let empId, firstName, lastName, password, dept;
  
  if (data && typeof data === 'object') {
    empId = data.empId;
    firstName = data.firstName;
    lastName = data.lastName;
    password = data.password;
    dept = data.dept;
  }

  if (!dept) return { success:false, error:'Please select a department.' };
  if (!empId || !password) return { success:false, error:'Missing required fields' };

  const sheet = getSheet('Users');
  const users = allRows(sheet);

  if (users.find(u => u.empId === empId))
    return { success:false, error:'Employee ID already registered.' };

  const createdAt = ts();
  const newRow    = SHEET_SCHEMAS.Users.map(h => {
    const map = { empId, firstName, lastName, password, dept, bio: '', createdAt };
    return map[h] !== undefined ? map[h] : '';
  });
  sheet.appendRow(newRow);

  return { success:true, user:{ empId, firstName, lastName, dept, bio:'' } };
}

function loginUser(data) {
  // When called from google.script.run, data is passed as an object
  let identifier, password, method;
  
  if (data && typeof data === 'object') {
    identifier = data.identifier;
    password = data.password;
    method = data.method;
  } else {
    identifier = data;
    password = arguments[1];
    method = arguments[2];
  }

  Logger.log('[loginUser] Received: identifier=' + identifier + ', pw.length=' + (password||'').length);
  
  if (!identifier || !password) {
    Logger.log('[loginUser] Missing identifier or password');
    return { success:false, error:'Missing credentials' };
  }

  const sheet   = getSheet('Users');
  const rows    = sheet.getDataRange().getValues();
  const headers = rows[0];

  Logger.log('[loginUser] Searching for: ' + identifier);

  for (let i = 1; i < rows.length; i++) {
    const u = Object.fromEntries(headers.map((h, idx) => [h, rows[i][idx]]));
    const empIdMatch = String(u.empId) === String(identifier);
    const pwMatch = u.password === password;
    
    Logger.log('[loginUser] Row ' + i + ': empId=' + u.empId + ' (match=' + empIdMatch + '), pw=' + (u.password||'<empty>') + ' (match=' + pwMatch + ')');

    if (empIdMatch && pwMatch) {
      Logger.log('[loginUser] ✓ Match found for ' + identifier);
      delete u.password;
      return { success:true, user:u };
    }
  }
  Logger.log('[loginUser] ✗ No match found for ' + identifier);
  return { success:false, error:'Invalid credentials.' };
}

function logoutUser(data) {
  return { success:true };
}

function updatePhoto(data) {
  const { userId, photoBase64 } = data;
  return updateRecordByField('Users', 'id', userId, { photoBase64 });
}

function updateBio(data) {
  const { userId, bio } = data;
  return updateRecordByField('Users', 'id', userId, { bio });
}

// ─────────────────────────────────────────────
// 5. TASKS & TIMER
// ─────────────────────────────────────────────
function getTasks(data) {
  const { empId, startDate, endDate, searchQuery } = data || {};
  let tasks = allRows(getSheet('Tasks'));

  Logger.log('[getTasks] empId=' + empId + ', startDate=' + startDate + ', endDate=' + endDate + ', total rows=' + tasks.length);

  if (empId)       tasks = tasks.filter(t => String(t.empId) === String(empId));
  if (startDate)   tasks = tasks.filter(t => t.date   >= startDate);
  if (endDate)     tasks = tasks.filter(t => t.date   <= endDate);

  if (searchQuery) {
    const q = searchQuery.toLowerCase();
    tasks = tasks.filter(t =>
      String(t.taskName).toLowerCase().includes(q) ||
      String(t.source).toLowerCase().includes(q)
    );
  }

  tasks.sort((a,b) => (String(b.date)||'').localeCompare(String(a.date)||'') || (String(b.startTime)||'').localeCompare(String(a.startTime)||''));
  Logger.log('[getTasks] Returning ' + tasks.length + ' tasks for empId=' + empId);
  return { success:true, tasks };
}

function addTask(data) {
  const id = uid();
  const task = { id, ...data, createdAt:ts() };
  const row  = SHEET_SCHEMAS['Tasks'].map(h => task[h] !== undefined ? task[h] : '');
  Logger.log('[addTask] Adding task: id=' + id + ', empId=' + task.empId + ', taskName=' + task.taskName + ', date=' + task.date);
  getSheet('Tasks').appendRow(row);
  return { success:true, task };
}

// ── NEW: update remarks on an existing task ──────────────────────
function updateTaskRemark(data) {
  const { taskId, remarks } = data || {};
  if (!taskId) return { success:false, error:'Missing taskId' };
  Logger.log('[updateTaskRemark] Updating task ' + taskId + ' with remarks: ' + remarks);
  return updateRecordByField('Tasks', 'id', taskId, { remarks: remarks || '' });
}

function timerStart(data) {
  // TimerLogs functionality is now merged with Tasks
  // This endpoint deprecated but kept for compatibility
  return { success:true, timerId:Utilities.getUuid() };
}

function timerStop(data) {
  // TimerLogs functionality is now merged with Tasks
  // This endpoint deprecated but kept for compatibility
  return { success:true };
}

// ─────────────────────────────────────────────
// 6. ACTIVITY LOGGING
// ─────────────────────────────────────────────

// Single event (legacy / fallback)
function logActivity(data) {
  const row = SHEET_SCHEMAS['ActivityLog'].map(h => {
    if (h === 'timestamp') return ts();
    if (h === 'status')    return data.status || 'SUCCESS';
    return data[h] || '';
  });
  getSheet('ActivityLog').appendRow(row);
  return { success:true };
}

// ── NEW: Batch insert from ActivityTracker ──────────────────────
// Accepts { action: 'batchLog', events: [ {...}, {...} ] }
// Uses setValues() for a single API call — much faster than appendRow() in a loop.
function batchLogActivities(data) {
  const { events } = data || {};
  if (!events || !Array.isArray(events) || events.length === 0) {
    return { success:true, inserted:0, message:'No events to log' };
  }

  const schema = SHEET_SCHEMAS['ActivityLog'];
  const sheet  = getSheet('ActivityLog');

  const rows = events.map(ev => schema.map(h => {
    switch (h) {
      case 'timestamp': return ev.timestamp || ts();
      case 'status':    return ev.status    || 'SUCCESS';
      default:          return ev[h] != null ? String(ev[h]).slice(0, 500) : '';
    }
  }));

  if (rows.length > 0) {
    try {
      const startRow = sheet.getLastRow() + 1;
      sheet.getRange(startRow, 1, rows.length, schema.length).setValues(rows);
      Logger.log('✓ Batch logged ' + rows.length + ' events to ActivityLog');
    } catch (err) {
      Logger.log('✗ Batch log error: ' + err.message);
      return { success:false, error:err.message, inserted:0 };
    }
  }

  return { success:true, inserted:rows.length, message:rows.length + ' events logged to ActivityLog' };
}

// ─────────────────────────────────────────────
// 7. ADMIN READ FUNCTIONS
// ─────────────────────────────────────────────
function getAllUsers() {
  const users = allRows(getSheet('Users')).map(u => {
    const user = { ...u };
    delete user.password;
    return user;
  });
  return { success:true, users };
}

function getActivityLog(data) {
  const { empId, action, startDate, limit } = data || {};
  let logs = allRows(getSheet('ActivityLog'));

  if (empId)     logs = logs.filter(l => l.empId  === empId);
  if (action)    logs = logs.filter(l => l.action === action);
  if (startDate) logs = logs.filter(l => String(l.timestamp||'') >= startDate);

  logs.sort((a,b) => String(b.timestamp||'').localeCompare(String(a.timestamp||'')));
  if (limit) logs = logs.slice(0, limit);

  return { success:true, logs };
}

function getDashboardStats() {
  const users    = allRows(getSheet('Users'));
  const tasks    = allRows(getSheet('Tasks'));
  const logs     = allRows(getSheet('ActivityLog'));

  const today      = todayStr();
  const totalMins  = tasks.reduce((s,t) => s + Number(t.durationMinutes||0), 0);
  const todayTasks = tasks.filter(t => t.date === today).length;
  const todayLogins= logs.filter(l => l.action === 'LOGIN' && String(l.timestamp||'').startsWith(today)).length;

  // Event-type breakdown from ActivityLog
  const actionCounts = {};
  logs.forEach(l => { actionCounts[l.action] = (actionCounts[l.action]||0)+1; });

  return {
    success: true,
    stats: {
      totalUsers:       users.length,
      totalTasks:       tasks.length,
      todayTasks,
      totalMins,
      totalActivities:  logs.length,
      todayLogins,
      actionBreakdown:  actionCounts
    }
  };
}

// ── NEW: Get user-specific statistics for profile page ──
function getUserStats(data) {
  const { empId } = data || {};
  if (!empId) return { success:false, error:'Missing empId' };

  const tasks = allRows(getSheet('Tasks'));
  const userTasks = tasks.filter(t => String(t.empId) === String(empId));

  Logger.log('[getUserStats] empId=' + empId + ', found=' + userTasks.length + ' tasks');

  // Calculate stats
  const totalMins    = userTasks.reduce((s,t) => s + Number(t.durationMinutes||0), 0);
  const totalHours   = (totalMins / 60).toFixed(1);
  const activeDates  = [...new Set(userTasks.map(t => t.date).filter(d => d))];
  const activeDays   = activeDates.length;
  const avgHoursDay  = activeDays > 0 ? (totalHours / activeDays).toFixed(1) : 0;

  return {
    success: true,
    stats: {
      totalTasksLogged: userTasks.length,
      totalHours:       totalHours,
      activeDays:       activeDays,
      avgHoursPerDay:   avgHoursDay,
      totalMinutes:     totalMins,
      lastTaskDate:     activeDates.length > 0 ? activeDates.sort().reverse()[0] : null
    },
    timestamp: ts()
  };
}

// ─────────────────────────────────────────────
// 9. DEPARTMENT MANAGEMENT
// ─────────────────────────────────────────────
function changeDept(data) {
  data = data || {};
  const { empId, newDept, adminEmail } = data;
  if (!empId)   return { success:false, error:'Missing empId' };
  if (!newDept) return { success:false, error:'Missing newDept' };

  const sheet   = getSheet('Users');
  const rows    = sheet.getDataRange().getValues();
  if (rows.length <= 1) return { success:false, error:'No users found' };

  const headers       = rows[0];
  const empIdIndex    = headers.indexOf('empId');
  const deptIndex     = headers.indexOf('dept');

  if (empIdIndex === -1 || deptIndex === -1)
    return { success:false, error:'Users sheet missing required columns' };

  for (let i=1; i<rows.length; i++) {
    if (String(rows[i][empIdIndex]) === String(empId)) {
      const oldDept = rows[i][deptIndex];
      sheet.getRange(i+1, deptIndex+1).setValue(newDept);

      const logRow = SHEET_SCHEMAS.DeptChanges.map(h => {
        const m = { empId, oldDept, newDept, changedAt:ts(), changedBy:adminEmail||'admin' };
        return m[h] || '';
      });
      getSheet('DeptChanges').appendRow(logRow);
      return { success:true, oldDept, newDept };
    }
  }
  return { success:false, error:'User not found' };
}

function getDeptChanges(data) {
  const { empId } = data || {};
  let changes = allRows(getSheet('DeptChanges'));
  if (empId) changes = changes.filter(c => c.empId === empId);
  changes.sort((a,b) => String(b.changedAt||'').localeCompare(String(a.changedAt||'')));
  return { success:true, changes };
}

// ─────────────────────────────────────────────
// 10. UTILITY HELPERS
// ─────────────────────────────────────────────

// Update a single matching row
function updateRecordByField(sheetName, searchField, searchValue, updates) {
  const sheet   = getSheet(sheetName);
  const data    = sheet.getDataRange().getValues();
  if (data.length <= 1) return { success:false, error:'Not found' };

  const headers     = data[0];
  const searchIndex = headers.indexOf(searchField);
  if (searchIndex === -1) return { success:false, error:'Search field not found' };

  for (let i=1; i<data.length; i++) {
    if (String(data[i][searchIndex]) === String(searchValue)) {
      Object.keys(updates).forEach(key => {
        const colIndex = headers.indexOf(key);
        if (colIndex !== -1) sheet.getRange(i+1, colIndex+1).setValue(updates[key]);
      });
      return { success:true };
    }
  }
  return { success:false, error:'Record not found' };
}

// Update ALL matching rows (e.g. TasksByempId)
function updateAllRecordsByField(sheetName, searchField, searchValue, updates) {
  const sheet   = getSheet(sheetName);
  const data    = sheet.getDataRange().getValues();
  if (data.length <= 1) return;

  const headers     = data[0];
  const searchIndex = headers.indexOf(searchField);
  if (searchIndex === -1) return;

  for (let i=1; i<data.length; i++) {
    if (String(data[i][searchIndex]) === String(searchValue)) {
      Object.keys(updates).forEach(key => {
        const colIndex = headers.indexOf(key);
        if (colIndex !== -1) sheet.getRange(i+1, colIndex+1).setValue(updates[key]);
      });
    }
  }
}

// ─────────────────────────────────────────────
// 11. INITIALIZATION & SEEDING
// ─────────────────────────────────────────────

// Run this once after pasting the script
function initializeAllSheets() {
  Object.keys(SHEET_SCHEMAS).forEach(name => getSheet(name));
  Logger.log('✓ All sheets initialized (v6.0 schema - simplified)');
  return 'System v6.0 initialized — all sheets ready.';
}

// Run this for a fresh start with demo data
function initializeAllSheetsAndSeed() {
  Object.keys(SHEET_SCHEMAS).forEach(name => getSheet(name));

  // Seed Users (7 columns: empId, firstName, lastName, password, dept, bio, createdAt)
  const usersSheet = getSheet('Users');
  if (allRows(usersSheet).length === 0) {
    const now = ts();
    usersSheet.appendRow(['GHZ-0001', 'Izumi', 'Miyamura', 'izumipassword', 'PRODUCT DEPARTMENT', '', now]);
    usersSheet.appendRow(['GHZ-1231', 'Dasadad', 'User', 'password123', 'MARKETING', '', now]);
  }

  // Seed Tasks (10 columns: id, empId, taskName, date, startTime, endTime, durationMinutes, source, remarks, createdAt)
  const tasksSheet = getSheet('Tasks');
  if (allRows(tasksSheet).length === 0) {
    const now = ts();
    tasksSheet.appendRow([uid(), 'GHZ-0001', 'Prepare Report', todayStr(), '09:00', '09:30', 30, 'manual', '', now]);
    tasksSheet.appendRow([uid(), 'GHZ-1231', 'Client Call', todayStr(), '10:00', '10:30', 30, 'manual', '', now]);
  }

  // Seed ActivityLog (10 columns: timestamp, empId, dept, action, details, page, element, duration, userAgent, sessionId, status)
  const logSheet = getSheet('ActivityLog');
  if (allRows(logSheet).length === 0) {
    logSheet.appendRow([ts(), 'GHZ-0001', 'PRODUCT DEPARTMENT', 'LOGIN', 'Login: GHZ-0001', 'login', '', '', 'seeded', 'sess_seed001', 'SUCCESS']);
  }

  // Seed DeptChanges (5 columns: empId, oldDept, newDept, changedAt, changedBy)
  const deptSheet = getSheet('DeptChanges');
  if (allRows(deptSheet).length === 0) {
    deptSheet.appendRow(['GHZ-0001', 'R&D', 'PRODUCT DEPARTMENT', ts(), 'admin']);
  }

  Logger.log('✓ Sheets seeded with demo data.');
  return 'Sheets initialized and seeded with demo data.';
}

// Wipe and rebuild from scratch
function resetAndSeedAllSheets() {
  const ss = getSpreadsheet();
  Object.keys(SHEET_SCHEMAS).forEach(name => {
    const sheet = ss.getSheetByName(name);
    if (sheet) ss.deleteSheet(sheet);
  });
  initializeAllSheetsAndSeed();
  Logger.log('✓ Full reset complete.');
  return 'Reset complete.';
}

// ─────────────────────────────────────────────
// 12. ACTIVITY LOG REPORTS
//     Run these from the Apps Script editor to
//     get quick analytics on tracked events.
// ─────────────────────────────────────────────

// Returns a summary of all action types and their counts
function getActivitySummary() {
  const logs = allRows(getSheet('ActivityLog'));
  const summary = {};
  logs.forEach(l => { summary[l.action] = (summary[l.action]||0)+1; });
  const sorted = Object.entries(summary).sort((a,b)=>b[1]-a[1]);
  Logger.log('== Activity Summary ==');
  sorted.forEach(([action,count]) => Logger.log(`  ${action}: ${count}`));
  return sorted;
}

// Returns the last N events for a given empId
function getRecentActivityForEmployee(empId, limit) {
  limit = limit || 20;
  const logs = allRows(getSheet('ActivityLog'))
    .filter(l => l.empId === empId)
    .sort((a,b) => String(b.timestamp||'').localeCompare(String(a.timestamp||'')))
    .slice(0, limit);
  Logger.log(`== Recent ${limit} events for ${empId} ==`);
  logs.forEach(l => Logger.log(`  [${l.timestamp}] ${l.action} — ${l.details}`));
  return logs;
}

// Returns daily activity counts for the past N days
function getDailyActivityTrend(days) {
  days = days || 7;
  const logs  = allRows(getSheet('ActivityLog'));
  const trend = {};
  for (let i=0; i<days; i++) {
    const d = new Date(); d.setDate(d.getDate()-i);
    const ds = d.toISOString().split('T')[0];
    trend[ds] = logs.filter(l => String(l.timestamp||'').startsWith(ds)).length;
  }
  Logger.log('== Daily Activity Trend ==');
  Object.entries(trend).sort().reverse().forEach(([date,count]) => Logger.log(`  ${date}: ${count} events`));
  return trend;
}

// ─────────────────────────────────────────────
// 13. VISUAL DASHBOARD GENERATOR
//     Run generateDashboardVisuals() from the
//     editor to create charts in a new sheet.
// ─────────────────────────────────────────────
function generateDashboardVisuals() {
  const ss        = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheetName = 'Visual Dashboard';
  let   dashSheet = ss.getSheetByName(sheetName);

  if (dashSheet) {
    dashSheet.clear();
    dashSheet.getCharts().forEach(c => dashSheet.removeChart(c));
  } else {
    dashSheet = ss.insertSheet(sheetName);
  }

  // Data queries (hidden columns A-I)
  dashSheet.getRange('A1').setFormula(
    '=QUERY(Tasks!F:J, "SELECT F, SUM(J) WHERE F IS NOT NULL AND F != \'taskName\' GROUP BY F LABEL F \'Task\', SUM(J) \'Total Mins\'")'
  );
  dashSheet.getRange('D1').setFormula(
    '=QUERY(Tasks!F:J, "SELECT G, SUM(J) WHERE G IS NOT NULL AND G != \'date\' GROUP BY G LABEL G \'Date\', SUM(J) \'Total Mins\'")'
  );
  dashSheet.getRange('G1').setFormula(
    '=QUERY(ActivityLog!A:N, "SELECT F, COUNT(A) WHERE F IS NOT NULL AND F != \'action\' GROUP BY F LABEL F \'Action\', COUNT(A) \'Count\'")'
  );

  // Doughnut: time per task category
  const doughnut = dashSheet.newChart()
    .setChartType(Charts.ChartType.PIE)
    .addRange(dashSheet.getRange('A1:B100'))
    .setPosition(2, 2, 0, 0)
    .setOption('title', 'Time Spent per Task Category')
    .setOption('pieHole', 0.5)
    .setOption('colors', ['#1a3af5','#9333ea','#fbbf24','#ef4444','#10b981','#06b6d4','#ec4899'])
    .setOption('width', 420).setOption('height', 300)
    .build();
  dashSheet.insertChart(doughnut);

  // Line: daily productivity trend
  const line = dashSheet.newChart()
    .setChartType(Charts.ChartType.LINE)
    .addRange(dashSheet.getRange('D1:E100'))
    .setPosition(2, 9, 0, 0)
    .setOption('title', 'Daily Productivity Trend (Minutes)')
    .setOption('colors', ['#1a3af5'])
    .setOption('width', 520).setOption('height', 300)
    .build();
  dashSheet.insertChart(line);

  // Bar: activity event breakdown
  const bar = dashSheet.newChart()
    .setChartType(Charts.ChartType.BAR)
    .addRange(dashSheet.getRange('G1:H100'))
    .setPosition(14, 2, 0, 0)
    .setOption('title', 'Activity Event Breakdown (All Users)')
    .setOption('colors', ['#1a3af5'])
    .setOption('width', 900).setOption('height', 380)
    .build();
  dashSheet.insertChart(bar);

  Logger.log('✓ Visual Dashboard generated.');
  return 'Visual Dashboard created/refreshed.';
}

// ─────────────────────────────────────────────
// 14. ENHANCED DATA SYNC FUNCTIONS
//     Additional utilities for comprehensive
//     web app ↔ Sheets integration
// ─────────────────────────────────────────────

// Batch create multiple tasks at once
// Useful for syncing bulk task data from web app
function batchCreateTasks(data) {
  const { tasks } = data || {};
  if (!tasks || !Array.isArray(tasks) || tasks.length === 0) {
    return { success:false, inserted:0, message:'No tasks provided' };
  }

  const schema = SHEET_SCHEMAS['Tasks'];
  const sheet  = getSheet('Tasks');
  const rows   = tasks.map(task => schema.map(h => {
    switch (h) {
      case 'id':        return uid();
      case 'createdAt': return ts();
      case 'status':    return task.status || 'Completed';
      default:          return task[h] != null ? String(task[h]).slice(0, 500) : '';
    }
  }));

  if (rows.length > 0) {
    try {
      const startRow = sheet.getLastRow() + 1;
      sheet.getRange(startRow, 1, rows.length, schema.length).setValues(rows);
      Logger.log('✓ Bulk created ' + rows.length + ' tasks');
      return { success:true, inserted:rows.length };
    } catch (err) {
      Logger.log('✗ Bulk task creation error: ' + err.message);
      return { success:false, error:err.message, inserted:0 };
    }
  }
  return { success:true, inserted:0 };
}

// Get comprehensive sync report for monitoring
function getSyncReport() {
  const users = allRows(getSheet('Users'));
  const tasks = allRows(getSheet('Tasks'));
  const logs  = allRows(getSheet('ActivityLog'));
  const timers = allRows(getSheet('TimerLogs'));
  const deptChanges = allRows(getSheet('DeptChanges'));

  const today = todayStr();
  const now = new Date();

  const report = {
    syncTime: ts(),
    sheets: {
      Users: { rowCount: users.length },
      Tasks: { rowCount: tasks.length, todayCount: tasks.filter(t => t.date === today).length },
      ActivityLog: { rowCount: logs.length, todayCount: logs.filter(l => String(l.timestamp||'').startsWith(today)).length },
      TimerLogs: { rowCount: timers.length },
      DeptChanges: { rowCount: deptChanges.length }
    },
    stats: {
      activeUsers: users.length,
      tasksToday: tasks.filter(t => t.date === today).length,
      totalActivities: logs.length,
      eventTypes: {},
      topUsers: []
    }
  };

  // Event breakdown
  logs.forEach(l => {
    report.stats.eventTypes[l.action] = (report.stats.eventTypes[l.action] || 0) + 1;
  });

  // Top 5 most active users
  const userActivity = {};
  logs.forEach(l => {
    if (l.empId) userActivity[l.empId] = (userActivity[l.empId] || 0) + 1;
  });
  report.stats.topUsers = Object.entries(userActivity)
    .sort((a, b) => b[1] - a[1])
    .slice(0, 5)
    .map(([empId, count]) => ({ empId, eventCount: count }));

  return report;
}

// Export activity data for a specific user
function exportUserActivity(data) {
  const { empId, daysBack } = data || {};
  if (!empId) return { success:false, error:'Missing empId' };

  const days = daysBack || 30;
  const cutoff = new Date();
  cutoff.setDate(cutoff.getDate() - days);
  const cutoffStr = cutoff.toISOString();

  const logs = allRows(getSheet('ActivityLog'))
    .filter(l => l.empId === empId && String(l.timestamp||'') >= cutoffStr)
    .sort((a,b) => String(b.timestamp||'').localeCompare(String(a.timestamp||'')));

  const tasks = allRows(getSheet('Tasks'))
    .filter(t => t.empId === empId && t.date >= cutoff.toISOString().split('T')[0])
    .sort((a,b) => b.date.localeCompare(a.date));

  return {
    success: true,
    empId: empId,
    exportDate: ts(),
    activityCount: logs.length,
    taskCount: tasks.length,
    activities: logs.slice(0, 100),
    tasks: tasks.slice(0, 50)
  };
}

// Validate data integrity across sheets
function validateDataIntegrity() {
  const issues = [];

  const users = allRows(getSheet('Users'));
  const userIds = new Set(users.map(u => u.id));

  // Check Tasks sheet
  const tasks = allRows(getSheet('Tasks'));
  tasks.forEach((t, idx) => {
    if (t.userId && !userIds.has(t.userId)) {
      issues.push(`Tasks[${idx+2}]: Invalid userId reference: ${t.userId}`);
    }
  });

  // Check TimerLogs sheet
  const timers = allRows(getSheet('TimerLogs'));
  timers.forEach((t, idx) => {
    if (t.userId && !userIds.has(t.userId)) {
      issues.push(`TimerLogs[${idx+2}]: Invalid userId reference: ${t.userId}`);
    }
  });

  // Check for duplicate IDs
  const allIds = [];
  users.forEach(u => allIds.push({ sheet: 'Users', id: u.id }));
  tasks.forEach(t => allIds.push({ sheet: 'Tasks', id: t.id }));
  timers.forEach(t => allIds.push({ sheet: 'TimerLogs', id: t.id }));

  const idMap = {};
  allIds.forEach(item => {
    if (idMap[item.id]) {
      issues.push(`Duplicate ID ${item.id} in ${item.sheet} and ${idMap[item.id]}`);
    } else {
      idMap[item.id] = item.sheet;
    }
  });

  return {
    success: true,
    isValid: issues.length === 0,
    issueCount: issues.length,
    issues: issues
  };
}

// Clear old activity logs (older than specified days)
function clearOldActivityLogs(data) {
  const { daysToKeep } = data || {};
  const keep = daysToKeep || 90;

  const cutoff = new Date();
  cutoff.setDate(cutoff.getDate() - keep);
  const cutoffStr = cutoff.toISOString();

  const sheet = getSheet('ActivityLog');
  const rows = sheet.getDataRange().getValues();
  if (rows.length <= 1) return { success:true, deleted:0 };

  const headers = rows[0];
  const tsIndex = headers.indexOf('timestamp');
  let deletedCount = 0;

  // Delete from bottom to top to avoid index issues
  for (let i = rows.length - 1; i > 0; i--) {
    if (String(rows[i][tsIndex] || '') < cutoffStr) {
      sheet.deleteRow(i + 1);
      deletedCount++;
    }
  }

  Logger.log(`✓ Deleted ${deletedCount} old activity logs (before ${cutoff.toDateString()})`);
  return { success:true, deleted:deletedCount };
}

// Flush all pending events from browser
function flushPendingEvents(data) {
  const { events } = data || {};
  if (!events || !Array.isArray(events)) {
    return batchLogActivities({ events: [] });
  }
  return batchLogActivities({ events: events });
}

// Generate activity summary by department
function getActivityByDepartment() {
  const logs = allRows(getSheet('ActivityLog'));
  const deptActivity = {};

  logs.forEach(l => {
    if (l.dept) {
      if (!deptActivity[l.dept]) {
        deptActivity[l.dept] = { events: 0, users: new Set(), actions: {} };
      }
      deptActivity[l.dept].events++;
      if (l.userId) deptActivity[l.dept].users.add(l.userId);
      deptActivity[l.dept].actions[l.action] = (deptActivity[l.dept].actions[l.action] || 0) + 1;
    }
  });

  // Convert to JSON-serializable format
  const report = {};
  Object.entries(deptActivity).forEach(([dept, data]) => {
    report[dept] = {
      events: data.events,
      uniqueUsers: data.users.size,
      actions: data.actions
    };
  });

  return {
    success: true,
    timestamp: ts(),
    departmentBreakdown: report
  };
}

// ─────────────────────────────────────────────
// 15. DIAGNOSTIC & DEBUGGING FUNCTIONS
//     Use these to troubleshoot sync issues
// ─────────────────────────────────────────────

// Diagnostic report: Check system health
function getDiagnosticReport() {
  try {
    // Verify sheets exist
    const sheetStatus = {};
    Object.keys(SHEET_SCHEMAS).forEach(name => {
      try {
        const sheet = getSheet(name);
        const rows = sheet.getDataRange().getValues();
        sheetStatus[name] = {
          status: 'OK',
          rowCount: rows.length,
          colCount: rows[0] ? rows[0].length : 0
        };
      } catch (err) {
        sheetStatus[name] = { status: 'ERROR', error: err.message };
      }
    });

    // Count data in each sheet
    const dataSummary = {
      Users: allRows(getSheet('Users')).length,
      Tasks: allRows(getSheet('Tasks')).length,
      ActivityLog: allRows(getSheet('ActivityLog')).length,
      TimerLogs: allRows(getSheet('TimerLogs')).length,
      DeptChanges: allRows(getSheet('DeptChanges')).length
    };

    return {
      success: true,
      timestamp: ts(),
      spreadsheetId: SPREADSHEET_ID,
      spreadsheetUrl: `https://docs.google.com/spreadsheets/d/${SPREADSHEET_ID}/edit`,
      sheetsStatus: sheetStatus,
      dataSummary: dataSummary,
      isHealthy: Object.values(sheetStatus).every(s => s.status === 'OK'),
      message: Object.values(sheetStatus).every(s => s.status === 'OK') 
        ? '✓ All systems operational' 
        : '✗ Some sheets have issues'
    };
  } catch (err) {
    return {
      success: false,
      error: err.message,
      timestamp: ts()
    };
  }
}

// Force sync test: Send test data
function testSync(data) {
  const { testTaskName } = data || {};
  
  // Create a test task
  const testTask = {
    userId: 'test_user_' + Date.now(),
    empId: 'TEST-9999',
    userEmail: 'test@gigahertz.com',
    dept: 'TEST',
    taskName: testTaskName || 'TEST SYNC TASK: ' + new Date().toLocaleTimeString(),
    date: todayStr(),
    startTime: new Date().toLocaleTimeString('en-US', { hour: '2-digit', minute: '2-digit' }),
    endTime: new Date().toLocaleTimeString('en-US', { hour: '2-digit', minute: '2-digit' }),
    durationMinutes: 5,
    source: 'TEST',
    remarks: 'This is a test sync - if you see this in Tasks sheet, sync is working!',
    status: 'TEST'
  };

  // Log test activity
  const testActivity = {
    userId: testTask.userId,
    empId: testTask.empId,
    dept: testTask.dept,
    action: 'TEST_SYNC',
    details: 'Testing sync connection to Google Sheets',
    page: 'diagnostic',
    element: 'test',
    userAgent: 'GoogleAppsScript/Diagnostic',
    sessionId: 'test_' + Date.now(),
    status: 'TEST'
  };

  try {
    // Add to Tasks
    addTask(testTask);
    
    // Add to ActivityLog
    logActivity(testActivity);

    return {
      success: true,
      message: '✓ Test data written to sheets! Check Tasks sheet and ActivityLog.',
      testData: {
        task: testTask,
        activity: testActivity
      },
      timestamp: ts(),
      instructions: 'Go to Google Sheet and look for rows with "TEST" in them. If you see them, sync is working!'
    };
  } catch (err) {
    return {
      success: false,
      error: err.message,
      timestamp: ts()
    };
  }
}

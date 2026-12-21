function doGet(e) {
  if (e && e.parameter && e.parameter.api === 'inspect_adhoc') {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var ash = ss.getSheetByName('Adhoc_Tasks');
    var adata = ash ? ash.getDataRange().getValues() : [];
    var ssh = ss.getSheetByName('Shubham Bade');
    var sdata = ssh ? ssh.getDataRange().getValues() : [];
    return ContentService.createTextOutput(JSON.stringify({
      adhoc: adata,
      shubham: sdata
    })).setMimeType(ContentService.MimeType.JSON);
  }
  if (e && e.parameter && e.parameter.api === 'ensure_video_cols') {
    var report = ensureVideoColumnOnAllTaskSheets();
    return ContentService.createTextOutput(JSON.stringify(report)).setMimeType(ContentService.MimeType.JSON);
  }
  var template = HtmlService.createTemplateFromFile('Index');
  var empId = (e && e.parameter && e.parameter.empId) ? e.parameter.empId : "";
  var role = (e && e.parameter && e.parameter.role) ? e.parameter.role : "";
  var name = (e && e.parameter && e.parameter.name) ? e.parameter.name : "";
  template.empId = empId;
  template.portalEmpId = empId;
  template.role = role;
  template.empName = name;
  return template.evaluate()
      .setTitle('Yash Marketing ERP & Task Manager')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// Endpoint used by Master App Bridge when uploading Drive photos reliably
function doPost(e) {
  try {
    var payload = JSON.parse(e.postData.contents);
    if (payload.action === 'uploadPhotoToDrive') {
      var resUrl = savePhotoLocallyToDrive(payload.base64Data, payload.mimeType, payload.fileName);
      return ContentService.createTextOutput(JSON.stringify({ success: true, url: resUrl }))
        .setMimeType(ContentService.MimeType.JSON);
    }
    if (payload.action === 'deleteDriveFileByUrl') {
      var m = String(payload.url || "").match(/\/d\/([a-zA-Z0-9_-]+)/);
      if (m && m[1]) {
        DriveApp.getFileById(m[1]).setTrashed(true);
      }
      return ContentService.createTextOutput(JSON.stringify({ success: true }))
        .setMimeType(ContentService.MimeType.JSON);
    }
    return ContentService.createTextOutput(JSON.stringify({ success: false, message: 'Unknown POST action' }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch(err) {
    return ContentService.createTextOutput(JSON.stringify({ success: false, message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function verifyLogin(empId, password) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var passSheet = ss.getSheetByName("password");
  var masterSheet = ss.getSheetByName("Staff Master") || ss.getSheetByName("staff master");
  
  var cleanInput = (empId || "").toString().trim().toLowerCase().replace(/[^a-z0-9]/g, "");
  var rawInput = (empId || "").toString().trim().toLowerCase();
  var matchedEmpName = "";
  var isSso = (password === "SSO_BYPASS");

  // 1. Try matching in password sheet
  if (passSheet) {
    var passData = passSheet.getDataRange().getValues();
    for (var i = 1; i < passData.length; i++) {
      var rawId = passData[i][0] ? passData[i][0].toString().trim() : "";
      var cleanSheetId = rawId.toLowerCase().replace(/[^a-z0-9]/g, "");
      var sheetPass = passData[i][1] ? passData[i][1].toString().trim() : "";

      if ((cleanSheetId === cleanInput || rawId.toLowerCase() === rawInput) && (sheetPass === password.toString().trim() || isSso)) {
        matchedEmpName = findEmployeeName(rawId);
        break;
      }
    }
  }

  // 2. If SSO_BYPASS and not matched in password sheet, match directly in Staff Master by ID or Name!
  if (!matchedEmpName && masterSheet && isSso) {
    var masterData = masterSheet.getDataRange().getValues();
    for (var m = 1; m < masterData.length; m++) {
      var mId = masterData[m][0] ? masterData[m][0].toString().trim() : "";
      var mName = masterData[m][1] ? masterData[m][1].toString().trim() : "";
      var cleanMId = mId.toLowerCase().replace(/[^a-z0-9]/g, "");
      var cleanMName = mName.toLowerCase().replace(/[^a-z0-9]/g, "");

      if (cleanMId === cleanInput || cleanMName === cleanInput || mName.toLowerCase() === rawInput) {
        matchedEmpName = mName;
        break;
      }
    }
  }

  // 3. Fallback for staff personal sheet directly if named tab exists in spreadsheet
  if (!matchedEmpName && isSso && rawInput) {
    var allSheets = ss.getSheets();
    for (var s = 0; s < allSheets.length; s++) {
      var sName = allSheets[s].getName().trim();
      var cleanSName = sName.toLowerCase().replace(/[^a-z0-9]/g, "");
      if (cleanSName === cleanInput || sName.toLowerCase() === rawInput) {
        matchedEmpName = sName;
        break;
      }
    }
  }

  if (matchedEmpName !== "") {
    var role = getStaffRoleByName(matchedEmpName);
    if (isExcludedSalesRole(role)) {
      return { success: false, message: "Salesman / Sales Boy role ke liye Task App nahi hai." };
    }
    try {
      var staffSh = ss.getSheetByName(matchedEmpName);
      if (!staffSh) {
        setupStaffTaskSheet(matchedEmpName, role);
      }
    } catch(e) {}
    var scores = getStaffScoresBreakdown(matchedEmpName);
    return { success: true, name: matchedEmpName, role: role, scores: scores };
  }
  return { success: false, message: "Galat Employee ID ya Password!" };
}

function isExcludedSalesRole(role) {
  var r = String(role || "").toLowerCase().trim();
  return r === "sales boy" || r === "salesman" || r === "sales man" || r === "sales";
}

function getStaffListForAdmin() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("staff master"); 
  if (!sheet) return [];
  var allData = sheet.getDataRange().getValues();
  if (allData.length <= 1) return [];
  var list = [];
  var roles = [];
  for (var i = 1; i < allData.length; i++) {
    var name = allData[i][1] ? allData[i][1].toString().trim() : "";
    var role = allData[i][5] ? allData[i][5].toString().trim() : (allData[i][4] ? allData[i][4].toString().trim() : "");
    if (isExcludedSalesRole(role)) continue;
    if (name !== "" && list.indexOf("👤 " + name) === -1) list.push("👤 " + name);
    if (role !== "" && role.toLowerCase() !== "owner" && role.toLowerCase() !== "ceo" && role.toLowerCase() !== "admin" && roles.indexOf("🏢 Team: " + role) === -1) {
      roles.push("🏢 Team: " + role);
    }
  }
  return ["👥 All Staff"].concat(roles).concat(["------------------"]).concat(list);
}

function getStaffListForOneTimeAssign() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("staff master");
  if (!sheet) return { staff: [], teams: [] };
  var allData = sheet.getDataRange().getValues();
  if (allData.length <= 1) return { staff: [], teams: [] };

  var staffOpts = [];
  var teamSet = {};
  var teamsOpts = [];
  var seenStaff = {};

  for (var i = 1; i < allData.length; i++) {
    var name = allData[i][1] ? allData[i][1].toString().trim() : "";
    var role = allData[i][5] ? allData[i][5].toString().trim() : (allData[i][4] ? allData[i][4].toString().trim() : "Staff");
    if (isExcludedSalesRole(role)) continue;
    var rClean = role.toLowerCase();
    if (name && !seenStaff[name.toLowerCase()]) {
      seenStaff[name.toLowerCase()] = true;
      staffOpts.push({ value: "👤 " + name, label: "👤 " + name + " (" + role + ")" });
    }
    if (role && rClean !== "owner" && rClean !== "ceo" && rClean !== "admin" && !teamSet[rClean]) {
      teamSet[rClean] = true;
      teamsOpts.push({ value: "🏢 Team: " + role, label: "🏢 Team: " + role });
    }
  }
  return { staff: staffOpts, teams: teamsOpts };
}

function findEmployeeName(empId) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var masterSheet = ss.getSheetByName("staff master");
  var passSheet = ss.getSheetByName("password");
  if (masterSheet && passSheet) {
    var passData = passSheet.getDataRange().getValues();
    var masterData = masterSheet.getDataRange().getValues();
    // Try to match ID directly in staff master first
    for (var m = 1; m < masterData.length; m++) {
      if (masterData[m][0] && masterData[m][0].toString().trim().toLowerCase() === empId.toString().trim().toLowerCase()) {
        return masterData[m][1] ? masterData[m][1].toString().trim() : "Employee " + empId;
      }
    }
    // Fallback: match by row in password sheet
    for (var i = 1; i < passData.length; i++) {
      if (passData[i][0].toString().trim().toLowerCase() === empId.toString().trim().toLowerCase()) {
        var rowVal = masterSheet.getRange(i + 1, 2).getValue();
        if (rowVal) return rowVal.toString().trim();
      }
    }
  }
  return "Employee " + empId;
}

function getStaffRoleByName(empName) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("staff master");
  if (!sheet || !empName) return "Staff";
  var allData = sheet.getDataRange().getValues();
  var target = String(empName).toLowerCase().trim();
  for (var i = 1; i < allData.length; i++) {
    var name = allData[i][1] ? allData[i][1].toString().trim() : "";
    if (name && name.toLowerCase() === target) {
      var r = allData[i][5] ? allData[i][5].toString().trim() : (allData[i][4] ? allData[i][4].toString().trim() : "Staff");
      if (r.toLowerCase() === "owner") return "CEO";
      return r;
    }
  }
  return "Staff";
}

function formatTimeFriendly(val) {
  try {
    if (!val) return "";
    if (val instanceof Date) {
      if (val.getFullYear() <= 1970) {
        var h = val.getHours();
        var m = val.getMinutes();
        var ampm = h >= 12 ? "PM" : "AM";
        var h12 = h % 12;
        if (h12 === 0) h12 = 12;
        var hStr = (h12 < 10 ? "0" : "") + h12;
        var mStr = (m < 10 ? "0" : "") + m;
        return hStr + ":" + mStr + " " + ampm;
      } else {
        return Utilities.formatDate(val, Session.getScriptTimeZone(), "dd MMM, hh:mm a");
      }
    }
    var str = String(val).trim();
    if (str.indexOf("1899") !== -1 || str.indexOf("1900") !== -1) {
      var tMatch = str.match(/(\d{1,2}):(\d{2})(?::(\d{2}))?/);
      if (tMatch) {
        var rawH = parseInt(tMatch[1], 10);
        var rawM = parseInt(tMatch[2], 10);
        var a = rawH >= 12 ? "PM" : "AM";
        var hh = rawH % 12;
        if (hh === 0) hh = 12;
        var hhStr = (hh < 10 ? "0" : "") + hh;
        var mmStr = (rawM < 10 ? "0" : "") + rawM;
        return hhStr + ":" + mmStr + " " + a;
      }
    }
    str = str.replace(/\s*GMT.*$/i, "").replace(/\s*\([^)]*\)$/i, "").trim();
    var timeMatch = str.match(/(\d{1,2}):(\d{2})(?::\d{2})?\s*(am|pm)?/i);
    if (timeMatch && !timeMatch[3]) {
      var rawH = parseInt(timeMatch[1], 10);
      var rawM = parseInt(timeMatch[2], 10);
      if (!isNaN(rawH) && !isNaN(rawM) && rawH < 24 && rawM < 60) {
        var a = rawH >= 12 ? "PM" : "AM";
        var hh = rawH % 12;
        if (hh === 0) hh = 12;
        var hhStr = (hh < 10 ? "0" : "") + hh;
        var mmStr = (rawM < 10 ? "0" : "") + rawM;
        var convertedTime = hhStr + ":" + mmStr + " " + a;
        return str.replace(timeMatch[0], convertedTime);
      }
    }
    return str;
  } catch(e) { return (val || "").toString().replace(/\s*GMT.*/i, "").trim(); }
}

// 📌 7-PERIOD SCORE CALCULATION
function getStaffScoresBreakdown(staffName) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var subSheet = ss.getSheetByName("Task_Submissions");
  var role = getStaffRoleByName(staffName);

  var rawPts = { daily: 0, weekly: 0, lastWeek: 0, monthly: 0, lastMonth: 0, currentQuarter: 0, lastQuarter: 0, yearly: 0 };
  
  var tz = Session.getScriptTimeZone();
  var now = new Date();
  var todayStr = Utilities.formatDate(now, tz, "yyyy-MM-dd");

  var dayOfWeek = now.getDay();
  var diffToMon = (dayOfWeek === 0 ? -6 : 1) - dayOfWeek;
  var startOfWeek = new Date(now.getFullYear(), now.getMonth(), now.getDate() + diffToMon, 0, 0, 0, 0);
  var startOfLastWeek = new Date(startOfWeek.getTime() - (7 * 24 * 60 * 60 * 1000));

  var currYear = now.getFullYear();
  var currMonth = now.getMonth();
  var lastMonthYear = currMonth === 0 ? currYear - 1 : currYear;
  var lastMonth = currMonth === 0 ? 11 : currMonth - 1;

  var currQuarter = Math.floor(currMonth / 3);
  var lastQuarter = currQuarter === 0 ? 3 : currQuarter - 1;
  var lastQuarterYear = currQuarter === 0 ? currYear - 1 : currYear;

  var targetClean = staffName ? staffName.toString().trim().toUpperCase() : "";

  if (subSheet && subSheet.getLastRow() > 1) {
    var subData = subSheet.getDataRange().getValues();
    for (var j = 1; j < subData.length; j++) {
      var rStaff = subData[j][1] ? subData[j][1].toString().trim().toUpperCase() : "";
      if (targetClean !== "" && rStaff !== targetClean && !rStaff.includes(targetClean) && !targetClean.includes(rStaff)) continue;

      var pts = parseFloat(subData[j][10]) || 0;
      if (pts <= 0) continue;

      var rawDate = subData[j][0];
      var subDate = null;
      if (rawDate instanceof Date) {
        subDate = rawDate;
      } else if (rawDate) {
        var dStr = String(rawDate).trim();
        subDate = new Date(dStr);
        if (isNaN(subDate.getTime())) subDate = new Date(dStr.replace(" ", "T"));
      }
      if (!subDate || isNaN(subDate.getTime())) continue;

      var subYear = subDate.getFullYear();
      var subMonth = subDate.getMonth();
      var subDateStr = Utilities.formatDate(subDate, tz, "yyyy-MM-dd");
      var subQuarter = Math.floor(subMonth / 3);

      if (subDateStr === todayStr) rawPts.daily += pts;
      if (subDate >= startOfWeek) rawPts.weekly += pts;
      if (subDate >= startOfLastWeek && subDate < startOfWeek) rawPts.lastWeek += pts;
      if (subYear === currYear && subMonth === currMonth) rawPts.monthly += pts;
      if (subYear === lastMonthYear && subMonth === lastMonth) rawPts.lastMonth += pts;
      if (subYear === currYear && subQuarter === currQuarter) rawPts.currentQuarter += pts;
      if (subYear === lastQuarterYear && subQuarter === lastQuarter) rawPts.lastQuarter += pts;
      if (subYear === currYear) rawPts.yearly += pts;
    }
  }

  // Count routine tasks for realistic target calculation
  var routineDaily = 0;
  var routineWeekly = 0;
  var routineMonthly = 0;
  try {
    var rTasks = getTasksForRole(role, staffName);
    routineDaily = rTasks.filter(function(t) { return t.type === 'Daily'; }).length;
    routineWeekly = rTasks.filter(function(t) { return t.type === 'Weekly'; }).length;
    routineMonthly = rTasks.filter(function(t) { return t.type === 'Monthly'; }).length;
  } catch(e) {}

  if (routineDaily === 0) routineDaily = Math.max(1, Math.ceil(rawPts.daily / 10));

  var dailyMax = Math.max(rawPts.daily, routineDaily * 10, 10);
  var dailyPct = Math.min(100, Math.round((rawPts.daily / dailyMax) * 100));

  var dayOfWeekNum = (dayOfWeek === 0 ? 7 : dayOfWeek);
  var weeklyExpected = (routineDaily * dayOfWeekNum) + routineWeekly;
  var weeklyMax = Math.max(rawPts.weekly, weeklyExpected * 10, 10);
  var weeklyPct = Math.min(100, Math.round((rawPts.weekly / weeklyMax) * 100));

  var lastWkExpected = (routineDaily * 7) + routineWeekly;
  var lastWkMax = Math.max(rawPts.lastWeek, lastWkExpected * 10, 10);
  var lastWkPct = Math.min(100, Math.round((rawPts.lastWeek / lastWkMax) * 100));

  var dayOfMonth = now.getDate();
  var monthlyExpected = (routineDaily * dayOfMonth) + (routineWeekly * Math.ceil(dayOfMonth / 7)) + routineMonthly;
  var monthlyMax = Math.max(rawPts.monthly, monthlyExpected * 10, 10);
  var monthlyPct = Math.min(100, Math.round((rawPts.monthly / monthlyMax) * 100));

  var lastMoExpected = (routineDaily * 30) + (routineWeekly * 4) + routineMonthly;
  var lastMoMax = Math.max(rawPts.lastMonth, lastMoExpected * 10, 10);
  var lastMoPct = Math.min(100, Math.round((rawPts.lastMonth / lastMoMax) * 100));

  var qtrMax = Math.max(rawPts.currentQuarter, monthlyExpected * 3 * 10, 10);
  var qtrPct = Math.min(100, Math.round((rawPts.currentQuarter / qtrMax) * 100));

  var lastQtrMax = Math.max(rawPts.lastQuarter, lastMoExpected * 3 * 10, 10);
  var lastQtrPct = Math.min(100, Math.round((rawPts.lastQuarter / lastQtrMax) * 100));

  var yrMax = Math.max(rawPts.yearly, lastMoExpected * 12 * 10, 10);
  var yrPct = Math.min(100, Math.round((rawPts.yearly / yrMax) * 100));

  return {
    daily: { percentage: dailyPct, earned: rawPts.daily, max: dailyMax },
    weekly: { percentage: weeklyPct, earned: rawPts.weekly, max: weeklyMax },
    lastWeek: { percentage: lastWkPct, earned: rawPts.lastWeek, max: lastWkMax },
    monthly: { percentage: monthlyPct, earned: rawPts.monthly, max: monthlyMax },
    lastMonth: { percentage: lastMoPct, earned: rawPts.lastMonth, max: lastMoMax },
    currentQuarter: { percentage: qtrPct, earned: rawPts.currentQuarter, max: qtrMax },
    lastQuarter: { percentage: lastQtrPct, earned: rawPts.lastQuarter, max: lastQtrMax },
    yearly: { percentage: yrPct, earned: rawPts.yearly, max: yrMax }
  };
}

// 📌 CEO SCOREBOARD FOR ALL STAFF
function getAllStaffScoreboard() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var masterSheet = ss.getSheetByName("staff master");
  if (!masterSheet) return [];
  
  var mData = masterSheet.getDataRange().getValues();
  var staffMap = {};
  var staffOrder = [];

  for (var i = 1; i < mData.length; i++) {
    var name = mData[i][1] ? mData[i][1].toString().trim() : "";
    var role = mData[i][5] ? mData[i][5].toString().trim() : (mData[i][4] ? mData[i][4].toString().trim() : "Staff");
    if (name && role.toLowerCase() !== "owner" && role.toLowerCase() !== "ceo" && role.toLowerCase() !== "admin" && !isExcludedSalesRole(role) && !staffMap[name.toUpperCase()]) {
      staffMap[name.toUpperCase()] = {
        name: name, role: role,
        daily: 0, weekly: 0, lastWeek: 0, monthly: 0, lastMonth: 0, currentQuarter: 0, lastQuarter: 0, yearly: 0
      };
      staffOrder.push(name.toUpperCase());
    }
  }

  var subSheet = ss.getSheetByName("Task_Submissions");
  if (subSheet && subSheet.getLastRow() > 1) {
    var subData = subSheet.getDataRange().getValues();
    var tz = Session.getScriptTimeZone();
    var now = new Date();
    var todayStr = Utilities.formatDate(now, tz, "yyyy-MM-dd");

    var dayOfWeek = now.getDay();
    var diffToMon = (dayOfWeek === 0 ? -6 : 1) - dayOfWeek;
    var startOfWeek = new Date(now.getFullYear(), now.getMonth(), now.getDate() + diffToMon, 0, 0, 0, 0);
  var startOfLastWeek = new Date(startOfWeek.getTime() - (7 * 24 * 60 * 60 * 1000));

    var currYear = now.getFullYear();
    var currMonth = now.getMonth();
    var lastMonthYear = currMonth === 0 ? currYear - 1 : currYear;
    var lastMonth = currMonth === 0 ? 11 : currMonth - 1;

    var currQuarter = Math.floor(currMonth / 3);
    var lastQuarter = currQuarter === 0 ? 3 : currQuarter - 1;
    var lastQuarterYear = currQuarter === 0 ? currYear - 1 : currYear;

    for (var j = 1; j < subData.length; j++) {
      var rStaff = subData[j][1] ? subData[j][1].toString().trim().toUpperCase() : "";
      if (!rStaff) continue;

      var matchKey = staffOrder.find(function(k) { return k === rStaff || k.includes(rStaff) || rStaff.includes(k); });
      if (!matchKey) continue;

      var pts = parseFloat(subData[j][10]) || 0;
      if (pts <= 0) continue;

      var rawDate = subData[j][0];
      var subDate = null;
      if (rawDate instanceof Date) {
        subDate = rawDate;
      } else if (rawDate) {
        var dStr = String(rawDate).trim();
        subDate = new Date(dStr);
        if (isNaN(subDate.getTime())) subDate = new Date(dStr.replace(" ", "T"));
      }
      if (!subDate || isNaN(subDate.getTime())) continue;

      var subYear = subDate.getFullYear();
      var subMonth = subDate.getMonth();
      var subDateStr = Utilities.formatDate(subDate, tz, "yyyy-MM-dd");
      var subQuarter = Math.floor(subMonth / 3);

      var entry = staffMap[matchKey];
      if (subDateStr === todayStr) entry.daily += pts;
      if (subDate >= startOfWeek) entry.weekly += pts;
      if (subDate >= startOfLastWeek && subDate < startOfWeek) entry.lastWeek += pts;
      if (subYear === currYear && subMonth === currMonth) entry.monthly += pts;
      if (subYear === lastMonthYear && subMonth === lastMonth) entry.lastMonth += pts;
      if (subYear === currYear && subQuarter === currQuarter) entry.currentQuarter += pts;
      if (subYear === lastQuarterYear && subQuarter === lastQuarter) entry.lastQuarter += pts;
      if (subYear === currYear) entry.yearly += pts;
    }
  }

  var result = [];
  for (var s = 0; s < staffOrder.length; s++) {
    var raw = staffMap[staffOrder[s]];
    
    var dailyMax = Math.max(raw.daily, 70);
    var dailyPct = Math.min(100, Math.round((raw.daily / dailyMax) * 100));

    var weeklyMax = Math.max(raw.weekly, 300);
    var weeklyPct = Math.min(100, Math.round((raw.weekly / weeklyMax) * 100));

    var lastWkMax = Math.max(raw.lastWeek, 300);
    var lastWkPct = Math.min(100, Math.round((raw.lastWeek / lastWkMax) * 100));

    var monthlyMax = Math.max(raw.monthly, 1000);
    var monthlyPct = Math.min(100, Math.round((raw.monthly / monthlyMax) * 100));

    var lastMoMax = Math.max(raw.lastMonth, 2100);
    var lastMoPct = Math.min(100, Math.round((raw.lastMonth / lastMoMax) * 100));

    var qtrMax = Math.max(raw.currentQuarter, 2100);
    var qtrPct = Math.min(100, Math.round((raw.currentQuarter / qtrMax) * 100));

    var lastQtrMax = Math.max(raw.lastQuarter, 6300);
    var lastQtrPct = Math.min(100, Math.round((raw.lastQuarter / lastQtrMax) * 100));

    var yrMax = Math.max(raw.yearly, 25200);
    var yrPct = Math.min(100, Math.round((raw.yearly / yrMax) * 100));

    result.push({
      name: raw.name,
      role: raw.role,
      rawMonthly: raw.monthly,
      daily: { percentage: dailyPct, earned: raw.daily, max: dailyMax },
      weekly: { percentage: weeklyPct, earned: raw.weekly, max: weeklyMax },
      lastWeek: { percentage: lastWkPct, earned: raw.lastWeek, max: lastWkMax },
      monthly: { percentage: monthlyPct, earned: raw.monthly, max: monthlyMax },
      lastMonth: { percentage: lastMoPct, earned: raw.lastMonth, max: lastMoMax },
      currentQuarter: { percentage: qtrPct, earned: raw.currentQuarter, max: qtrMax },
      lastQuarter: { percentage: lastQtrPct, earned: raw.lastQuarter, max: lastQtrMax },
      yearly: { percentage: yrPct, earned: raw.yearly, max: yrMax }
    });
  }
  result.sort(function(a, b) { return b.rawMonthly - a.rawMonthly; });
  return result;
}

// 📌 COMBINED ROUTINE & ASSIGNED TASKS (DAILY / WEEKLY / MONTHLY)

// =====================================================================
// PHASE 1: ZERO-TRAINING & DIGITAL TWIN HELPER FUNCTIONS
// =====================================================================
function getTimeSlotFromDeadline(deadlineStr) {
  if (!deadlineStr || deadlineStr === 'N/A' || deadlineStr === 'Jald') return 'morning';
  var lower = String(deadlineStr).toLowerCase().replace(/^.*\b1899\b\s*/i, '');
  var match = lower.match(/(\d{1,2}):(\d{2})(?::\d{2})?\s*(am|pm)?/i) || lower.match(/(\d{1,2})\s*(am|pm)/i);
  if (match) {
    var h = parseInt(match[1], 10);
    var m = (match.length >= 4 && /^\d{2}$/.test(match[2] || '')) ? parseInt(match[2], 10) : 0;
    var ampmRaw = (match.length >= 4 && /^\d{2}$/.test(match[2] || '')) ? match[3] : match[2];
    var isPm = (ampmRaw && ampmRaw.toLowerCase() === 'pm');
    var isAm = (ampmRaw && ampmRaw.toLowerCase() === 'am');
    if (isPm && h < 12) h += 12;
    if (isAm && h === 12) h = 0;
    if (h < 11 || (h === 11 && m <= 30)) return 'morning';
    if (h < 14 || (h === 14 && m <= 30)) return 'midday';
    if (h < 17 || (h === 17 && m <= 30)) return 'afternoon';
    return 'closing';
  }
  return 'morning';
}

function getSmartRoleDefaults(roleName, mainTask, subTask) {
  var role = String(roleName || '').toLowerCase();
  var task = String(mainTask || '').toLowerCase() + ' ' + String(subTask || '').toLowerCase();
  
  // ACCOUNTANT
  if (role.includes('account')) {
    if (task.includes('cash book') || task.includes('cash') || task.includes('hissab')) {
      return {
        sopSteps: [
          '1. Physical cash drawer mein sabhi notes & coins ko denomination-wise count karein (500x, 200x, 100x).',
          '2. Kal ke closing balance aur cash book se match karein.',
          '3. Din ke sabhi cash vouchers (Receipts & Payments) entry check karein.',
          '4. Net Physical Cash aur Book Balance 100% tally hone par hi register photo click karein.'
        ],
        goodSample: 'Clear, unblurred photo jisme: Date, Opening Cash, Denomination Tally, Total Receipts, Total Payments aur Net Cash clearly visible ho.',
        badSample: 'Sirf total amount ka rough paper scribble, dhundli photo, ya cash physical count kiye bina submit karna.',
        troubleshoot: 'Agar cash mein farq (discrepancy) aaye toh pehle last 3 payment vouchers check karein aur turant CEO ko report karein. Skip na karein.',
        checklist: ['Cash denomination count verify kar liya', 'Cash book entry tally ho gayi']
      };
    }
    if (task.includes('report') || task.includes('eod') || task.includes('sales') || task.includes('stock')) {
      return {
        sopSteps: [
          '1. ERP/Software mein jakar required report (Sales, Stock, Razorpay, Outstanding) download ya view karein.',
          '2. Date range aaj ki select karein (00:00 se abhi tak).',
          '3. Negative stock ya abnormal pending payments ko highlight karein.',
          '4. Report summary screen ka clear screenshot lekar upload karein.'
        ],
        goodSample: 'Full screen view jisme Date, Total Sales Volume, Outstanding figure aur verified status dikhta ho.',
        badSample: 'Phone se kaati hui aadhi screen jisme date ya total na dikhe, ya purane din ka data upload karna.',
        troubleshoot: 'Software down ho toh internet connection check karein, cache clear karein, ya offline Excel sheet mein manual tally ready rakhein.',
        checklist: ['Date filter correct set kiya', 'Total metrics cross-check kar liye']
      };
    }
  }

  // STORE MANAGER / WAREHOUSE
  if (role.includes('store') || role.includes('manager') || role.includes('warehouse')) {
    if (task.includes('order') || task.includes('dispatch') || task.includes('pack')) {
      return {
        sopSteps: [
          '1. Order list se items ka exact SKU, Color aur Quantity check karein.',
          '2. Har item ko physical box mein pack karne se pehle damage inspection karein.',
          '3. Invoice copy andar rakhein aur carton ke upar address label paste karein.',
          '4. Packed box ka photo click karke Dispatch confirm karein.'
        ],
        goodSample: 'Sealed carton photo jisme shop name, invoice number aur parcel label clearly legible ho.',
        badSample: 'Open box, bina tape ka carton, ya galat dealer ka address laga hona.',
        troubleshoot: 'Stock kam ho toh partial dispatch na karein; CRM aur CEO ko inform karke replacement item confirm karein.',
        checklist: ['Item quantity aur model check kiya', 'Carton tightly tape aur label kiya']
      };
    }
  }

  // SALES BOY / FIELD STAFF
  if (role.includes('sales')) {
    return {
      sopSteps: [
        '1. Target shop ya location par pahunch kar GPS location on karein.',
        '2. Dealer se milkar fresh order requirement aur outstanding payment par baat karein.',
        '3. Order book par stamp/signature lein.',
        '4. WhatsApp EOD report format mein total counter visits aur collected amount submit karein.'
      ],
      goodSample: 'Shop front with dealer / signed order sheet with clear payment breakdown.',
      badSample: 'Bina visit kiye purana order repeat karna ya incomplete counter feedback.',
      troubleshoot: 'Dealer available na ho toh next shop visit karein aur call par follow-up schedule karein.',
      checklist: ['GPS visit log verify kiya', 'Signed order sheet ready hai']
    };
  }

  // GENERAL DEFAULT
  return {
    sopSteps: [
      '1. Task ki di gayi deadline aur requirement ko dhyan se padhein.',
      '2. Standard process ke anusar work execute karein.',
      '3. Quality verify karein aur clear proof photo/screenshot click karein.',
      '4. Done button daba kar confirmation lein.'
    ],
    goodSample: 'Quality verified work meeting all deadline criteria with clear documentation.',
    badSample: 'Incomplete work, rushed submission without proof, or missed deadline.',
    troubleshoot: 'Kisi bhi issue ke liye apne supervisor ya WhatsApp group mein instant notify karein.',
    checklist: ['Kaam 100% complete ho gaya', 'Proof photo clear hai']
  };
}

function getRoleOnboardingGuide(roleName) {
  var role = String(roleName || 'Staff').trim();
  var rLower = role.toLowerCase();

  if (rLower.includes('account')) {
    return {
      role: role,
      title: 'Day-1 Operational Blueprint: Accountant',
      tagline: 'Zero-Discrepancy Financial Operations & Daily Tally System',
      mission: 'Aapka mukhya lakshya Yash Marketing ki har financial transaction ko 100% accurate, documented aur zero-discrepancy banana hai. Day-1 se closing cash aur register tally exact match hona chahiye.',
      rules: [
        'Kissi bhi transaction ko bina voucher ya receipt ke execute na karein.',
        'Har roz shaam 07:00 PM se pehle physical cash aur software closing balance match karein.',
        'Sabhi daily reports (Sales, Stock, Razorpay, Outstanding) 11:00 AM se pehle submit karein.'
      ],
      timeline: [
        { time: '09:30 AM - 10:00 AM', title: 'Opening Cash & Day Setup', desc: 'Kal ka closing cash physical drawer se count karein. Cash register mein opening entry note karein.' },
        { time: '10:00 AM - 11:00 AM', title: 'Daily Reports Generation', desc: 'ERP se Sales, Stock, Razorpay, Outstanding reports nikaal kar verify karein aur app par submit karein.' },
        { time: '11:00 AM - 02:00 PM', title: 'Ledger Entries & Vendor Vouchers', desc: 'Aane wale payments aur vendor bills ki entry Tally/ERP mein karein.' },
        { time: '02:00 PM - 05:00 PM', title: 'Bank Reconciliation & Collections', desc: 'Bank statement aur online UPI transactions ko sales accounts se reconcile karein.' },
        { time: '05:00 PM - 07:00 PM', title: 'Closing Cash Book & WhatsApp EOD', desc: 'Physical cash count karke register sign karein, Cash Book task mark karein aur EOD report send karein.' }
      ],
      benchmarks: {
        good: 'Full unblurred register page jisme denomination summary (500x, 200x, 100x), daily total aur net balance clean ho.',
        bad: 'Rough chit par pencil se likha total, ya bina physical cash count kiye man-pasand figure likhna.'
      },
      faq: [
        { q: 'Agar physical cash aur cash book mein difference aaye toh kya karein?', a: 'Sabse pehle din ke sabhi payment vouchers dubara total karein. Agar farq na mile toh turant CEO ko WhatsApp par escalate karein.' },
        { q: 'Internet ya ERP band ho toh reports kaise submit karein?', a: 'Offline Excel sheet mein manual tally karein aur register ka clear photo lekar task complete karein.' }
      ]
    };
  }

  if (rLower.includes('store') || rLower.includes('warehouse')) {
    return {
      role: role,
      title: 'Day-1 Operational Blueprint: Store Manager',
      tagline: 'Flawless Order Dispatch, Stock Safety & Zero Transit Damage',
      mission: 'Aapka lakshya har order ko bina kisi delay, 100% right items aur zero damage ke pack & dispatch karna hai.',
      rules: [
        'Har order carton pack karne se pehle items ka SKU aur quantity invoice se match karein.',
        'Packing tight honi chahiye taaki transit mein koi item damage na ho.',
        'Transporter handover ke baad LR number aur photo turant system mein update karein.'
      ],
      timeline: [
        { time: '09:30 AM - 10:30 AM', title: 'Morning Stock & Pending Orders', desc: 'Aaj ke fresh orders verify karein aur warehouse stock location check karein.' },
        { time: '10:30 AM - 02:00 PM', title: 'Picking, Packing & Quality Check', desc: 'Items pick karein, damage check karein aur tight carton packaging karein.' },
        { time: '02:00 PM - 05:00 PM', title: 'Courier / Transport Handover', desc: 'Transporters ko cartons handover karke LR slip receive karein.' },
        { time: '05:00 PM - 07:00 PM', title: 'Stock Inward & Day Closing', desc: 'Naye aaye stock ko shelf par arrange karein aur closing status update karein.' }
      ],
      benchmarks: {
        good: 'Properly taped brown carton jisme dealer ka label, invoice copy aur LR slip clearly marked ho.',
        bad: 'Dheela pack jisse saman bahar nikal sake ya bina label ka parcel.'
      },
      faq: [
        { q: 'Agar order ka koi item stock mein na ho toh?', a: 'Customer ko galat item na bhejein. CRM / CEO ko message karein aur confirm karein.' }
      ]
    };
  }

  return {
    role: role,
    title: 'Day-1 Operational Blueprint: ' + role,
    tagline: 'Standard Operational Discipline & High Performance System',
    mission: 'Aapka lakshya apne daily assigned tasks ko time par aur highest quality ke sath complete karna hai.',
    rules: [
      'Har task ki deadline ka samman karein aur on-time submit karein.',
      'Kaam pura hone ke baad clear proof upload karein.',
      'Shift khatam hone par Daily EOD report send karna anivarya hai.'
    ],
    timeline: [
      { time: 'Morning Shift', title: 'Shift Kickoff & Priorities', desc: 'Daily tab mein jakar aaj ke urgent tasks review karein aur execution shuru karein.' },
      { time: 'Midday Shift', title: 'Core Task Execution', desc: 'Main routine kaam pura karein aur proof upload karein.' },
      { time: 'Evening Shift', title: 'Verification & EOD', desc: 'Pending items check karein aur WhatsApp EOD report submit karein.' }
    ],
    benchmarks: {
      good: 'Timely submission with complete documentation and accurate proof.',
      bad: 'Overdue task without reason, incomplete proof, or lack of communication.'
    },
    faq: [
      { q: 'Task complete karne mein problem aaye toh?', a: 'Task card mein diye gaye SOP Stepper ko padhein ya direct supervisor se contact karein.' }
    ]
  };
}


// =====================================================================
// 📌 GET TASKS FOR STAFF & ROLE (PERSONAL STAFF SHEET OR ROLE SHEET)
// Supports both:
// 1. Modern 14-Column Table: Frequency, Task, SubTask, Deadline, Slot, Points, SOP, GoodSample, GoodPhoto, BadSample, BadPhoto, Troubleshoot, RefDoc, Video
// 2. Legacy 15-Column Layout (Daily cols 0-4, Weekly cols 5-9, Monthly cols 10-14)
// Priority: Sheet named after Staff Name (e.g. "Komal Gurap") -> Sheet named after Role (e.g. "Accountant")
// =====================================================================
// =====================================================================
// 🫂 SHADOW TASK ENGINE (OPTION 1: 1-TAP ABSENT / LEAVE COVERAGE + POINTS)
// =====================================================================
function getShadowSsHelper() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

function ensureShadowSheets(ss) {
  ss = ss || getShadowSsHelper();
  var cfg = ss.getSheetByName("Shadow_Config");
  if (!cfg) {
    cfg = ss.insertSheet("Shadow_Config");
    cfg.appendRow(["Primary Staff", "Primary Role", "Shadow Staff", "Shadow Role", "Updated At"]);
  }
  if (cfg.getLastRow() <= 1) {
    var ts = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm");
    cfg.appendRow(["Komal Gurap", "Accountant", "Rekha lotke", "CRM", ts]);
    cfg.appendRow(["Rekha lotke", "CRM", "Vrushali Kardile", "SMM", ts]);
    cfg.appendRow(["Vishal Gunjal", "Store Manager", "Shubham Bade", "MIS", ts]);
  }
  var abs = ss.getSheetByName("Daily_Absences");
  if (!abs) {
    abs = ss.insertSheet("Daily_Absences");
    abs.appendRow(["Date", "Absent Staff", "Shadow Staff", "Marked By", "Status", "Updated At"]);
  }
  return { cfg: cfg, abs: abs };
}

function normalizeShadowKey(name) {
  return String(name || "").replace("👤 ", "").trim().toUpperCase();
}

function getShadowRulesMap(ss) {
  var sheets = ensureShadowSheets(ss);
  var data = sheets.cfg.getDataRange().getValues();
  var map = {};
  var list = [];
  for (var i = 1; i < data.length; i++) {
    var pName = data[i][0] ? String(data[i][0]).trim() : "";
    var pRole = data[i][1] ? String(data[i][1]).trim() : "";
    var sName = data[i][2] ? String(data[i][2]).trim() : "";
    var sRole = data[i][3] ? String(data[i][3]).trim() : "";
    if (!pName || !sName) continue;
    var key = normalizeShadowKey(pName);
    map[key] = { primary: pName, primaryRole: pRole, shadow: sName, shadowRole: sRole, rowIdx: i + 1 };
  }
  Object.keys(map).forEach(function(k) { list.push(map[k]); });
  return { map: map, list: list };
}

function getTodayAbsenceState(ss) {
  ss = ss || getShadowSsHelper();
  var sheets = ensureShadowSheets(ss);
  var tz = Session.getScriptTimeZone();
  var todayStr = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd");
  var data = sheets.abs.getDataRange().getValues();
  var latestByStaff = {};
  for (var i = 1; i < data.length; i++) {
    var rawDate = data[i][0];
    var dStr = "";
    if (rawDate instanceof Date && !isNaN(rawDate.getTime())) {
      dStr = Utilities.formatDate(rawDate, tz, "yyyy-MM-dd");
    } else if (rawDate) {
      dStr = String(rawDate).trim().slice(0, 10);
    }
    if (dStr !== todayStr) continue;
    var aName = data[i][1] ? String(data[i][1]).trim() : "";
    var sName = data[i][2] ? String(data[i][2]).trim() : "";
    var markedBy = data[i][3] ? String(data[i][3]).trim() : "CEO";
    var status = data[i][4] ? String(data[i][4]).trim().toUpperCase() : "ACTIVE";
    if (!aName) continue;
    latestByStaff[normalizeShadowKey(aName)] = {
      absentName: aName,
      shadowName: sName,
      markedBy: markedBy,
      status: status,
      isActive: (status === "ACTIVE")
    };
  }
  var activeAbsents = {};
  Object.keys(latestByStaff).forEach(function(k) {
    if (latestByStaff[k].isActive) activeAbsents[k] = latestByStaff[k];
  });
  return { todayStr: todayStr, activeAbsents: activeAbsents };
}

function isMisExemptRole(role) {
  return String(role || "").toLowerCase().trim() === "mis";
}

function resolveActiveShadow(primaryName, rulesMap, activeAbsents) {
  // Direct 1-level shadow ONLY (no automatic chaining onto a 3rd staff member)
  var curKey = normalizeShadowKey(primaryName);
  var rule = rulesMap[curKey];
  if (!rule || !rule.shadow) return "";
  // If direct shadow is ALSO absent today, tasks remain as-is (do not chain forward)
  if (activeAbsents && activeAbsents[normalizeShadowKey(rule.shadow)]) return "";
  return rule.shadow;
}

function getPrimaryStaffCoveredTodayBy(shadowStaffName, ss) {
  ss = ss || getShadowSsHelper();
  var shadowKey = normalizeShadowKey(shadowStaffName);
  if (!shadowKey) return [];
  var rules = getShadowRulesMap(ss).map;
  var absState = getTodayAbsenceState(ss).activeAbsents;
  // If this shadow staff member is ALSO absent today, do not assign shadow tasks to them (stay as-is)
  if (absState[shadowKey]) return [];
  var covered = [];
  Object.keys(absState).forEach(function(absKey) {
    var absInfo = absState[absKey];
    var effectiveShadow = resolveActiveShadow(absInfo.absentName, rules, absState);
    if (effectiveShadow && normalizeShadowKey(effectiveShadow) === shadowKey) {
      covered.push(absInfo.absentName);
    }
  });
  return covered;
}

function getTodayNonMisAbsentBlocker(activeAbsents, excludeName) {
  var exKey = normalizeShadowKey(excludeName || "");
  var keys = Object.keys(activeAbsents || {});
  for (var i = 0; i < keys.length; i++) {
    var k = keys[i];
    if (exKey && k === exKey) continue;
    var aName = activeAbsents[k].absentName;
    var aRole = getStaffRoleByName(aName);
    if (!isMisExemptRole(aRole)) return aName;
  }
  return "";
}

// =====================================================================
// 💬 STAFF WHATSAPP GROUPS & COMPULSORY ONE-TIME SHARE TRACKER
// =====================================================================
function ensureWhatsappGroupSheet(ss) {
  ss = ss || getShadowSsHelper();
  var sh = ss.getSheetByName("Staff_WhatsApp_Groups");
  if (!sh) {
    sh = ss.insertSheet("Staff_WhatsApp_Groups");
    sh.appendRow(["Staff Name", "Role", "WhatsApp Group Name", "Updated By", "Updated At"]);
  }
  return sh;
}

function getStaffWhatsappGroupMap(ss) {
  ss = ss || getShadowSsHelper();
  var map = {};
  try {
    var sh = ss.getSheetByName("Staff_WhatsApp_Groups");
    if (sh && sh.getLastRow() > 1) {
      var rows = sh.getDataRange().getValues();
      for (var i = 1; i < rows.length; i++) {
        var sName = String(rows[i][0] || "").trim();
        var gName = String(rows[i][2] || "").trim();
        var key = normalizeShadowKey(sName);
        if (key && gName) map[key] = gName;
      }
    }
  } catch(e) {}
  return map;
}

function getStaffWhatsappGroupName(staffName, ss) {
  var clean = String(staffName || "").trim();
  if (!clean) return "Staff WhatsApp Group";
  var map = getStaffWhatsappGroupMap(ss);
  var key = normalizeShadowKey(clean);
  return map[key] || (clean + " WhatsApp Group");
}

function saveStaffWhatsappGroupRule(staffName, groupName, actorName) {
  var ss = getShadowSsHelper();
  var cleanStaff = String(staffName || "").trim();
  var cleanGroup = String(groupName || "").trim();
  if (!cleanStaff || !cleanGroup) {
    return { success: false, message: "Staff name aur WhatsApp Group name dono zaroori hain." };
  }
  var sh = ensureWhatsappGroupSheet(ss);
  var role = getStaffRoleByName(cleanStaff) || "Staff";
  var tz = Session.getScriptTimeZone();
  var nowStr = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd HH:mm:ss");
  var rows = sh.getDataRange().getValues();
  var targetKey = normalizeShadowKey(cleanStaff);
  var foundRow = -1;
  for (var i = 1; i < rows.length; i++) {
    if (normalizeShadowKey(rows[i][0]) === targetKey) {
      foundRow = i + 1;
      break;
    }
  }
  if (foundRow > 0) {
    sh.getRange(foundRow, 2).setValue(role);
    sh.getRange(foundRow, 3).setValue(cleanGroup);
    sh.getRange(foundRow, 4).setValue(actorName || "CEO");
    sh.getRange(foundRow, 5).setValue(nowStr);
  } else {
    sh.appendRow([cleanStaff, role, cleanGroup, actorName || "CEO", nowStr]);
  }
  SpreadsheetApp.flush();
  var data = getShadowManagementData();
  data.message = "✅ WhatsApp Group saved: " + cleanStaff + " ➔ " + cleanGroup;
  return data;
}

function markOneTimeWaGroupShared(staffName, taskName, groupName, proofUrl, mode) {
  var ss = getShadowSsHelper();
  var sh = ss.getSheetByName("OneTime_WA_Share_Log");
  if (!sh) {
    sh = ss.insertSheet("OneTime_WA_Share_Log");
    sh.appendRow(["Timestamp", "Staff Name", "Task Name", "WhatsApp Group", "Proof Photo URL", "Share Mode"]);
  }
  var tz = Session.getScriptTimeZone();
  var nowStr = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd HH:mm:ss");
  sh.appendRow([nowStr, String(staffName || ""), String(taskName || ""), String(groupName || ""), String(proofUrl || ""), String(mode || "WhatsApp Group")]);
  SpreadsheetApp.flush();
  return { success: true, loggedAt: nowStr };
}

function isRoutineDueTodayServer(deadlineStr, freqType, nowDate) {
  var freq = String(freqType || "Daily").toLowerCase();
  if (freq.indexOf("daily") !== -1) return true;
  var now = nowDate || new Date();
  var lower = String(deadlineStr || "").toLowerCase().trim();
  if (freq.indexOf("weekly") !== -1) {
    var daysArr = ["sunday", "monday", "tuesday", "wednesday", "thursday", "friday", "saturday"];
    var curDay = now.getDay();
    var targetDay = -1;
    for (var d = 0; d < daysArr.length; d++) {
      if (lower.indexOf(daysArr[d]) !== -1 || lower.indexOf(daysArr[d].slice(0, 3)) !== -1) { targetDay = d; break; }
    }
    if (targetDay === -1) targetDay = 1;
    return curDay === targetDay;
  }
  if (freq.indexOf("monthly") !== -1) {
    var cleaned = lower.replace(/(\d{1,2}):(\d{2})(?::\d{2})?\s*(am|pm)?/i, "").replace(/(\d{1,2})\s*(am|pm)/i, "").trim();
    var m = cleaned.match(/(\d{1,2})(?:st|nd|rd|th)?/i);
    var curDate = now.getDate();
    if (lower.indexOf("last") !== -1) {
      var lastDay = new Date(now.getFullYear(), now.getMonth() + 1, 0).getDate();
      return curDate === lastDay;
    }
    var tDate = m ? parseInt(m[1], 10) : 1;
    return curDate === tDate;
  }
  return true;
}

function getShadowManagementData() {
  var ss = getShadowSsHelper();
  var rulesObj = getShadowRulesMap(ss);
  var absObj = getTodayAbsenceState(ss);
  var nonMisHolder = getTodayNonMisAbsentBlocker(absObj.activeAbsents, "");
  var master = ss.getSheetByName("staff master");
  var staffList = [];
  var seen = {};
  if (master && master.getLastRow() > 1) {
    var mData = master.getDataRange().getValues();
    for (var i = 1; i < mData.length; i++) {
      var sName = mData[i][1] ? String(mData[i][1]).trim() : "";
      var sRole = mData[i][5] ? String(mData[i][5]).trim() : (mData[i][4] ? String(mData[i][4]).trim() : "Staff");
      var rLow = sRole.toLowerCase();
      if (!sName || rLow === "owner" || rLow === "ceo" || rLow === "admin" || isExcludedSalesRole(sRole)) continue;
      var key = normalizeShadowKey(sName);
      if (seen[key]) continue;
      seen[key] = true;
      var rule = rulesObj.map[key];
      var isAbsent = Boolean(absObj.activeAbsents[key]);
      var isMisEx = isMisExemptRole(sRole);
      var isLocked = (!isAbsent && !isMisEx && Boolean(nonMisHolder));
      var effectiveShadow = isAbsent ? resolveActiveShadow(sName, rulesObj.map, absObj.activeAbsents) : (rule ? rule.shadow : "");
      staffList.push({
        name: sName,
        role: sRole,
        isMisExempt: isMisEx,
        isAbsentToday: isAbsent,
        isLockedToday: isLocked,
        lockReason: isLocked ? ("Aaj " + nonMisHolder + " pehle se Absent hain — Chutti nahi milegi") : "",
        configuredShadow: rule ? rule.shadow : "",
        effectiveShadow: effectiveShadow,
        whatsappGroupName: getStaffWhatsappGroupName(sName, ss)
      });
    }
  }
  var absentCount = Object.keys(absObj.activeAbsents).length;
  return {
    success: true,
    todayDate: absObj.todayStr,
    absentCount: absentCount,
    nonMisAbsentName: nonMisHolder,
    staffList: staffList,
    rules: rulesObj.list
  };
}

function toggleStaffAbsentToday(absentName, markAbsent, markedBy) {
  var ss = getShadowSsHelper();
  var cleanAbsent = String(absentName || "").replace("👤 ", "").trim();
  if (!cleanAbsent) return { success: false, message: "Staff name missing!" };
  var sheets = ensureShadowSheets(ss);
  var rulesObj = getShadowRulesMap(ss);
  var absObj = getTodayAbsenceState(ss);
  var rule = rulesObj.map[normalizeShadowKey(cleanAbsent)];
  var shadowName = rule ? rule.shadow : "";
  var targetRole = getStaffRoleByName(cleanAbsent);
  var targetIsMis = isMisExemptRole(targetRole);
  if (markAbsent) {
    if (!targetIsMis) {
      var blocker = getTodayNonMisAbsentBlocker(absObj.activeAbsents, cleanAbsent);
      if (blocker) {
        return {
          success: false,
          lockedBy: blocker,
          message: "🚫 Chutti Lock: Aaj " + blocker + " pehle se Absent hain — ek din mein sirf 1 staff chutti le sakta hai (sirf MIS ko chhodke)!"
        };
      }
      var coveringNow = getPrimaryStaffCoveredTodayBy(cleanAbsent, ss);
      if (coveringNow.length > 0) {
        return {
          success: false,
          lockedBy: coveringNow[0],
          message: "🚫 Chutti Lock: " + cleanAbsent + " aaj " + coveringNow.join(", ") + " ka Shadow kaam kar rahe hain — aaj chutti nahi mil sakti!"
        };
      }
    }
    if (!shadowName && !targetIsMis) {
      return { success: false, message: cleanAbsent + " ka koi Shadow set nahi hai — pehle neeche Shadow assign karein!" };
    }
  }
  var tz = Session.getScriptTimeZone();
  var now = new Date();
  var nowStr = Utilities.formatDate(now, tz, "yyyy-MM-dd HH:mm:ss");
  var canonicalAbsent = rule ? rule.primary : cleanAbsent;
  var statusVal = markAbsent ? "ACTIVE" : "CANCELLED";
  sheets.abs.appendRow([absObj.todayStr, canonicalAbsent, shadowName, String(markedBy || "CEO"), statusVal, nowStr]);
  SpreadsheetApp.flush();
  var updated = getShadowManagementData();
  updated.message = markAbsent ? ("🏖️ " + canonicalAbsent + " Absent marked ➔ Shadow: " + shadowName + " ON!") : ("✅ " + canonicalAbsent + " marked Present (Shadow OFF).");
  return updated;
}

function saveShadowMappingRule(primaryStaff, shadowStaff) {
  var ss = getShadowSsHelper();
  var pClean = String(primaryStaff || "").replace("👤 ", "").trim();
  var sClean = String(shadowStaff || "").replace("👤 ", "").trim();
  if (!pClean || !sClean) return { success: false, message: "Primary aur Shadow dono chunein!" };
  if (normalizeShadowKey(pClean) === normalizeShadowKey(sClean)) return { success: false, message: "Primary aur Shadow same staff nahi ho sakte!" };
  var pRole = getStaffRoleByName(pClean);
  var sRole = getStaffRoleByName(sClean);
  if (isExcludedSalesRole(pRole) || isExcludedSalesRole(sRole)) return { success: false, message: "Salesman role excluded hai." };
  var sheets = ensureShadowSheets(ss);
  var rulesObj = getShadowRulesMap(ss);
  var ts = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm");
  var existing = rulesObj.map[normalizeShadowKey(pClean)];
  if (existing && existing.rowIdx) {
    sheets.cfg.getRange(existing.rowIdx, 1, 1, 5).setValues([[pClean, pRole, sClean, sRole, ts]]);
  } else {
    sheets.cfg.appendRow([pClean, pRole, sClean, sRole, ts]);
  }
  SpreadsheetApp.flush();
  var updated = getShadowManagementData();
  updated.message = "✅ Shadow Rule Saved: " + pClean + " ➔ " + sClean;
  return updated;
}

function getTasksForRole(role, staffName, skipShadow) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var taskList = [];
  var roleClean = role ? role.toLowerCase().trim() : "";
  var staffClean = staffName ? staffName.toString().trim() : "";

  // 1. FIND TARGET SHEET: Check Staff Name tab first, then Role tab
  var sheet = null;
  var sheetNameUsed = "";

  if (staffClean !== "") {
    sheet = ss.getSheetByName(staffClean);
    if (sheet) sheetNameUsed = staffClean;
    else {
      // Case-insensitive search across all sheets
      var allSheets = ss.getSheets();
      for (var s = 0; s < allSheets.length; s++) {
        var sName = allSheets[s].getName().trim();
        if (sName.toLowerCase() === staffClean.toLowerCase()) {
          sheet = allSheets[s];
          sheetNameUsed = sName;
          break;
        }
      }
    }
  }

  // 2. Fallback to Role tab if no personal staff tab
  if (!sheet && roleClean !== "") {
    var roleTarget = "";
    if (roleClean === "crm") roleTarget = "Sheet3";
    else if (roleClean === "accountant") roleTarget = "Accountant";
    else if (roleClean === "sales boy" || roleClean === "sales") roleTarget = "Sales Boy";
    else if (roleClean === "mis") roleTarget = "MIS";
    else if (roleClean === "store manager") roleTarget = "Store Manager";
    else roleTarget = role;

    sheet = ss.getSheetByName(roleTarget);
    if (sheet) sheetNameUsed = roleTarget;
    else {
      var allSheets = ss.getSheets();
      for (var r = 0; r < allSheets.length; r++) {
        var rName = allSheets[r].getName().trim();
        if (rName.toLowerCase() === roleClean.toLowerCase() || (roleTarget && rName.toLowerCase() === roleTarget.toLowerCase())) {
          sheet = allSheets[r];
          sheetNameUsed = rName;
          break;
        }
      }
    }
  }

  // 3. PARSE SHEET DATA IF FOUND
  if (sheet && sheet.getLastRow() >= 2) {
    var data = sheet.getDataRange().getValues();
    
    // Check if it's the Modern 14-Column table or Legacy format
    var h0 = data[0].map(function(h) { return String(h || '').toLowerCase().trim(); });
    var headerRowIdx = 0;
    var isModernTable = h0.some(function(h) {
      return h.includes('frequency') || h === 'type' || (h.includes('task') && !h.includes('daily'));
    });

    if (!isModernTable && data.length > 2) {
      var h1 = data[1].map(function(h) { return String(h || '').toLowerCase().trim(); });
      if (h1.some(function(h) { return h.includes('frequency') || h === 'type' || h.includes('sop'); })) {
        isModernTable = true;
        headerRowIdx = 1;
      }
    }

    if (isModernTable) {
      // A. MODERN 14-COLUMN FORMAT PARSING
      var activeHeaders = (headerRowIdx === 1)
        ? data[1].map(function(h) { return String(h || '').toLowerCase().trim(); })
        : h0;

      var colMap = {
        type: -1, task: -1, subTask: -1, deadline: -1, timeSlot: -1, points: -1,
        sop: -1, goodSample: -1, goodPhoto: -1, badSample: -1, badPhoto: -1,
        troubleshoot: -1, refPhoto: -1, video: -1
      };

      activeHeaders.forEach(function(h, idx) {
        if (h.includes('freq') || h === 'type') colMap.type = idx;
        else if (h.includes('subtask') || h.includes('sub task') || h === 'item') colMap.subTask = idx;
        else if (h.includes('task') && colMap.task === -1) colMap.task = idx;
        else if (h.includes('dead') || (h.includes('time') && !h.includes('slot'))) colMap.deadline = idx;
        else if (h.includes('slot') || h.includes('shift')) colMap.timeSlot = idx;
        else if (h.includes('point') || h.includes('score')) colMap.points = idx;
        else if (h.includes('sop') || h.includes('step') || h.includes('procedure')) colMap.sop = idx;
        else if (h.includes('good') && (h.includes('photo') || h.includes('img') || h.includes('url') || h.includes('link'))) colMap.goodPhoto = idx;
        else if (h.includes('good') || h.includes('acceptable')) colMap.goodSample = idx;
        else if (h.includes('bad') && (h.includes('photo') || h.includes('img') || h.includes('url') || h.includes('link'))) colMap.badPhoto = idx;
        else if (h.includes('bad') || h.includes('mistake') || h.includes('rejected')) colMap.badSample = idx;
        else if (h.includes('trouble') || h.includes('help') || h.includes('faq')) colMap.troubleshoot = idx;
        else if (h.includes('ref') || h.includes('doc') || h.includes('form')) colMap.refPhoto = idx;
        else if (h.includes('video') || h.includes('youtube') || h.includes('tutorial') || h === 'yt' || (h.includes('vid') && !h.includes('provid'))) colMap.video = idx;
      });

      if (colMap.task === -1) colMap.task = 1;
      if (colMap.type === -1) colMap.type = 0;
      if (colMap.subTask === -1) colMap.subTask = 2;
      if (colMap.deadline === -1) colMap.deadline = 3;

      var lastTask = "";
      var lastType = "Daily";

      for (var r = headerRowIdx + 1; r < data.length; r++) {
        var row = data[r];
        var rawType = colMap.type !== -1 && row[colMap.type] ? String(row[colMap.type]).trim() : "";
        var rawTask = colMap.task !== -1 && row[colMap.task] ? String(row[colMap.task]).trim() : "";
        var rawSub = colMap.subTask !== -1 && row[colMap.subTask] ? String(row[colMap.subTask]).trim() : "";

        if (!rawTask && !rawSub) continue;

        if (rawType) lastType = rawType;
        var curType = rawType || lastType;
        if (curType.toLowerCase().includes('daily')) curType = 'Daily';
        else if (curType.toLowerCase().includes('weekly')) curType = 'Weekly';
        else if (curType.toLowerCase().includes('monthly')) curType = 'Monthly';
        else if (curType.toLowerCase().includes('extra') || curType.toLowerCase().includes('one time') || curType.toLowerCase().includes('adhoc')) {
          // One-Time tasks belong in the Extra (One-Time) tab, handled via getAdhocTasksForStaff
          continue;
        }
        else curType = 'Daily';

        if (rawTask) lastTask = rawTask;
        var curTask = rawTask || lastTask;

        var rawDead = colMap.deadline !== -1 && row[colMap.deadline] ? formatTimeFriendly(row[colMap.deadline]) : "";
        if (!rawDead) {
          if (curType === 'Weekly') rawDead = "Monday, 07:00 PM";
          else if (curType === 'Monthly') rawDead = "1st of Month, 07:00 PM";
          else rawDead = "07:00 PM";
        }
        var rawSlot = colMap.timeSlot !== -1 && row[colMap.timeSlot] ? String(row[colMap.timeSlot]).trim() : "";
        if (!rawSlot) rawSlot = getTimeSlotFromDeadline(rawDead);

        var rawPoints = colMap.points !== -1 && row[colMap.points] ? parseInt(row[colMap.points], 10) || 10 : 10;
        var rawSop = colMap.sop !== -1 && row[colMap.sop] ? String(row[colMap.sop]).trim() : "";
        var rawGood = colMap.goodSample !== -1 && row[colMap.goodSample] ? String(row[colMap.goodSample]).trim() : "";
        var rawGoodPhoto = colMap.goodPhoto !== -1 && row[colMap.goodPhoto] ? String(row[colMap.goodPhoto]).trim() : "";
        var rawBad = colMap.badSample !== -1 && row[colMap.badSample] ? String(row[colMap.badSample]).trim() : "";
        var rawBadPhoto = colMap.badPhoto !== -1 && row[colMap.badPhoto] ? String(row[colMap.badPhoto]).trim() : "";
        var rawTrouble = colMap.troubleshoot !== -1 && row[colMap.troubleshoot] ? String(row[colMap.troubleshoot]).trim() : "";
        var rawRef = colMap.refPhoto !== -1 && row[colMap.refPhoto] ? String(row[colMap.refPhoto]).trim() : "";
        var rawVideo = colMap.video !== -1 && row[colMap.video] ? String(row[colMap.video]).trim() : "";
        if (colMap.video !== -1 && rawVideo !== "" && rawVideo.indexOf("http") === -1) {
          try {
            var rtLink = sheet.getRange(r + 1, colMap.video + 1).getRichTextValue().getLinkUrl();
            if (rtLink) rawVideo = rtLink.trim();
          } catch(rtErr) {}
        }

        // Fallback to smart role defaults if specific cell is empty
        var smartMeta = getSmartRoleDefaults(roleClean, curTask, rawSub);

        var sopSteps = [];
        if (rawSop) {
          sopSteps = rawSop.split(/\r?\n/).map(function(s) { return s.trim(); }).filter(Boolean);
        } else {
          sopSteps = smartMeta.sopSteps;
        }

        taskList.push({
          type: curType,
          task: curTask,
          subTask: rawSub || curTask,
          deadline: rawDead,
          timeSlot: rawSlot.toLowerCase(),
          points: rawPoints,
          sop: rawSop || smartMeta.sopSteps.join('\n'),
          sopSteps: sopSteps,
          goodSample: rawGood || smartMeta.goodSample,
          goodPhoto: rawGoodPhoto,
          badSample: rawBad || smartMeta.badSample,
          badPhoto: rawBadPhoto,
          troubleshoot: rawTrouble || smartMeta.troubleshoot,
          refPhoto: rawRef,
          sopVideo: rawVideo,
          sourceSheet: sheetNameUsed,
          status: "Pending ⏳"
        });
      }
    } else {
      // B. LEGACY 15-COLUMN FORMAT PARSING
      var extraLegacyVidCol = -1;
      for (var lhc = 15; lhc < h0.length; lhc++) {
        var lh = h0[lhc];
        var lh2 = (data.length > 1 && data[1][lhc]) ? String(data[1][lhc]).toLowerCase().trim() : "";
        if (lh.includes('video') || lh.includes('youtube') || lh2.includes('video') || lh2.includes('youtube')) {
          extraLegacyVidCol = lhc;
          break;
        }
      }
      var lastDailyTask = "", lastDailyDeadline = "", lastDailySop = "", lastDailyVideo = "";
      var lastWeeklyTask = "", lastWeeklyDeadline = "", lastWeeklySop = "", lastWeeklyVideo = "";
      var lastMonthlyTask = "", lastMonthlyDeadline = "", lastMonthlySop = "", lastMonthlyVideo = "";

      for (var i = 2; i < data.length; i++) {
        var dTask = data[i][0] ? data[i][0].toString().trim() : "";
        var dSub = data[i][1] ? data[i][1].toString().trim() : "";
        var dDead = formatTimeFriendly(data[i][2]);
        var dSop = data[i][3] ? data[i][3].toString().trim() : "";
        var dVid = data[i][4] ? data[i][4].toString().trim() : "";
        if (!dVid && extraLegacyVidCol !== -1 && data[i][extraLegacyVidCol]) dVid = String(data[i][extraLegacyVidCol]).trim();
        if (dTask !== "") { lastDailyTask = dTask; if(dDead) lastDailyDeadline = dDead; if(dSop) lastDailySop = dSop; if(dVid) lastDailyVideo = dVid; }
        if (dSub !== "" || (dTask !== "" && dSub === "")) {
          var curT = dTask !== "" ? dTask : lastDailyTask;
          var curD = dDead || lastDailyDeadline;
          var metaD = getSmartRoleDefaults(roleClean, curT, dSub);
          taskList.push({
            type: "Daily",
            task: curT,
            subTask: dSub,
            deadline: curD,
            timeSlot: getTimeSlotFromDeadline(curD),
            sop: dSop || lastDailySop || metaD.sopSteps.join('\n'),
            sopVideo: dVid || lastDailyVideo,
            sopSteps: dSop ? dSop.split(/\r?\n/).map(function(s){return s.trim();}).filter(Boolean) : metaD.sopSteps,
            goodSample: metaD.goodSample,
            goodPhoto: "",
            badSample: metaD.badSample,
            badPhoto: "",
            troubleshoot: metaD.troubleshoot,
            checklist: metaD.checklist,
            sourceSheet: sheetNameUsed,
            status: "Pending ⏳"
          });
        }

        var wTask = data[i][5] ? data[i][5].toString().trim() : "";
        var wSub = data[i][6] ? data[i][6].toString().trim() : "";
        var wDead = formatTimeFriendly(data[i][7]);
        var wSop = data[i][8] ? data[i][8].toString().trim() : "";
        var wVid = data[i][9] ? data[i][9].toString().trim() : "";
        if (!wVid && extraLegacyVidCol !== -1 && data[i][extraLegacyVidCol]) wVid = String(data[i][extraLegacyVidCol]).trim();
        if (wTask !== "") { lastWeeklyTask = wTask; if(wDead) lastWeeklyDeadline = wDead; if(wSop) lastWeeklySop = wSop; if(wVid) lastWeeklyVideo = wVid; }
        if (wSub !== "" || (wTask !== "" && wSub === "")) {
          var curWT = wTask !== "" ? wTask : lastWeeklyTask;
          var curWD = wDead || lastWeeklyDeadline;
          var metaW = getSmartRoleDefaults(roleClean, curWT, wSub);
          taskList.push({
            type: "Weekly",
            task: curWT,
            subTask: wSub,
            deadline: curWD,
            timeSlot: getTimeSlotFromDeadline(curWD),
            sop: wSop || lastWeeklySop || metaW.sopSteps.join('\n'),
            sopVideo: wVid || lastWeeklyVideo,
            sopSteps: wSop ? wSop.split(/\r?\n/).map(function(s){return s.trim();}).filter(Boolean) : metaW.sopSteps,
            goodSample: metaW.goodSample,
            goodPhoto: "",
            badSample: metaW.badSample,
            badPhoto: "",
            troubleshoot: metaW.troubleshoot,
            checklist: metaW.checklist,
            sourceSheet: sheetNameUsed,
            status: "Pending ⏳"
          });
        }

        var mTask = data[i][10] ? data[i][10].toString().trim() : "";
        var mSub = data[i][11] ? data[i][11].toString().trim() : "";
        var mDead = formatTimeFriendly(data[i][12]);
        var mSop = data[i][13] ? data[i][13].toString().trim() : "";
        var mVid = data[i][14] ? data[i][14].toString().trim() : "";
        if (!mVid && extraLegacyVidCol !== -1 && data[i][extraLegacyVidCol]) mVid = String(data[i][extraLegacyVidCol]).trim();
        if (mTask !== "") { lastMonthlyTask = mTask; if(mDead) lastMonthlyDeadline = mDead; if(mSop) lastMonthlySop = mSop; if(mVid) lastMonthlyVideo = mVid; }
        if (mSub !== "" || (mTask !== "" && mSub === "")) {
          var curMT = mTask !== "" ? mTask : lastMonthlyTask;
          var curMD = mDead || lastMonthlyDeadline;
          var metaM = getSmartRoleDefaults(roleClean, curMT, mSub);
          taskList.push({
            type: "Monthly",
            task: curMT,
            subTask: mSub,
            deadline: curMD,
            timeSlot: getTimeSlotFromDeadline(curMD),
            sop: mSop || lastMonthlySop || metaM.sopSteps.join('\n'),
            sopVideo: mVid || lastMonthlyVideo,
            sopSteps: mSop ? mSop.split(/\r?\n/).map(function(s){return s.trim();}).filter(Boolean) : metaM.sopSteps,
            goodSample: metaM.goodSample,
            goodPhoto: "",
            badSample: metaM.badSample,
            badPhoto: "",
            troubleshoot: metaM.troubleshoot,
            checklist: metaM.checklist,
            sourceSheet: sheetNameUsed,
            status: "Pending ⏳"
          });
        }
      }
    }
  }

  // 4. Fallback if taskList is empty: auto-generate standard tasks
  if (taskList.length === 0) {
    var defs = [
      { task: "Morning Shift Setup & Opening Review", sub: "Priority Verification", dead: "10:00 AM", slot: "morning", type: "Daily" },
      { task: "Core Operations & Checklist Execution", sub: "Daily Workflow", dead: "02:00 PM", slot: "midday", type: "Daily" },
      { task: "Closing Summary & WhatsApp EOD Report", sub: "EOD Verification", dead: "07:00 PM", slot: "closing", type: "Daily" }
    ];
    for (var d = 0; d < defs.length; d++) {
      var itemDef = defs[d];
      var metaDef = getSmartRoleDefaults(roleClean, itemDef.task, itemDef.sub);
      taskList.push({
        type: itemDef.type,
        task: itemDef.task,
        subTask: itemDef.sub,
        deadline: itemDef.dead,
        timeSlot: itemDef.slot,
        sop: metaDef.sopSteps.join('\n'),
        sopSteps: metaDef.sopSteps,
        goodSample: metaDef.goodSample,
        goodPhoto: "",
        badSample: metaDef.badSample,
        badPhoto: "",
        troubleshoot: metaDef.troubleshoot,
        checklist: metaDef.checklist,
        sourceSheet: "Default",
        status: "Pending ⏳"
      });
    }
  }

  if (roleClean === "sales boy" || roleClean === "sales") {
     taskList.push({ type: "Daily", task: "Send EOD Report on WhatsApp", subTask: "Screenshot & Final Update", deadline: "08:00 PM", timeSlot: "closing", sop: "", sopSteps: ["Take screenshot of day visits", "Share in group"], sopVideo: "", goodSample: "Complete counter visit list", badSample: "Incomplete visit log", troubleshoot: "If network slow, send SMS", status: "Pending ⏳" });
  }

    // 5. MERGE ASSIGNED DAILY, WEEKLY, MONTHLY TASKS FROM 'Adhoc_Tasks'
  var adhocSheet = ss.getSheetByName("Adhoc_Tasks");
  if (adhocSheet && adhocSheet.getLastRow() > 1) {
    var aData = adhocSheet.getDataRange().getValues();
    var aHeaders = aData[0].map(function(h) { return String(h || "").toLowerCase().trim(); });
    var aSopCol = 7;
    var aVidCol = 8;
    for (var ah = 0; ah < aHeaders.length; ah++) {
      if (aHeaders[ah].includes("sop") || aHeaders[ah].includes("step")) aSopCol = ah;
      if (aHeaders[ah].includes("video") || aHeaders[ah].includes("youtube")) aVidCol = ah;
    }
    function cleanDedupeKey(str) {
      return String(str || "").toLowerCase().replace(/[^a-z0-9]/g, "");
    }
    var seenAdhocKeys = {};
    var sClean = staffName ? staffName.toString().trim().toLowerCase() : "";
    // 🔻 DESCENDING ORDER: Merge newest assigned tasks first (without duplicating permanent sheet rows)
    for (var a = aData.length - 1; a >= 1; a--) {
      var aAssignee = aData[a][1] ? aData[a][1].toString().trim().toLowerCase() : "";
      var aDesc = aData[a][2] ? aData[a][2].toString().trim() : "";
      var aDead = aData[a][3] ? aData[a][3].toString().replace(/\s*GMT.*/i, "").trim() : "";
      var aStatus = aData[a][4] ? aData[a][4].toString().trim() : "";
      var aPhotos = aData[a][5] ? aData[a][5].toString().trim() : "";
      var aFreq = aData[a][6] ? aData[a][6].toString().trim() : "Extra (One Time)";
      var aSopRaw = (aSopCol < aData[a].length && aData[a][aSopCol]) ? aData[a][aSopCol].toString().trim() : "";
      var aVidRaw = (aVidCol < aData[a].length && aData[a][aVidCol]) ? aData[a][aVidCol].toString().trim() : "";

      if (aDesc === "") continue;

      var isMatch = false;
      if (aAssignee === sClean || aAssignee === roleClean || aAssignee === "all" || aAssignee === "everyone" || aAssignee === "all staff") isMatch = true;
      else if (aAssignee !== "" && sClean !== "" && (aAssignee.includes(sClean) || sClean.includes(aAssignee))) isMatch = true;
      else if (aAssignee.replace("team: ", "").trim() === roleClean) isMatch = true;

      if (!isMatch) continue;

      var aFLower = aFreq.toLowerCase().replace(/[-_]/g, " ").trim();
      var fType = "";
      if (aFLower.includes("daily") && !aFLower.includes("extra") && !aFLower.includes("one time") && !aFLower.includes("adhoc")) fType = "Daily";
      else if (aFLower.includes("weekly") && !aFLower.includes("extra") && !aFLower.includes("one time") && !aFLower.includes("adhoc")) fType = "Weekly";
      else if (aFLower.includes("monthly") && !aFLower.includes("extra") && !aFLower.includes("one time") && !aFLower.includes("adhoc")) fType = "Monthly";

      if (fType !== "") {
        var aParts = aDesc.split(/\s+-\s+(.+)/);
        var aTitleClean = cleanDedupeKey(aParts[0]);
        var aSubClean = cleanDedupeKey(aParts[1] || "");
        var aFullClean = cleanDedupeKey(aDesc);

        // Check if this task already exists in taskList from staff's permanent sheet
        var existingMatch = null;
        for (var ex = 0; ex < taskList.length; ex++) {
          var exItem = taskList[ex];
          if ((exItem.type || "").toLowerCase() !== fType.toLowerCase()) continue;
          var eTask = cleanDedupeKey(exItem.task);
          var eSub = cleanDedupeKey(exItem.subTask);
          var eFull = cleanDedupeKey((exItem.task || "") + " " + (exItem.subTask || ""));
          if (!eTask || !aTitleClean) continue;

          if (eFull === aFullClean || eTask === aFullClean) { existingMatch = exItem; break; }
          if (eTask === aTitleClean) {
            if (!aSubClean || aSubClean.indexOf("scheduledhar") === 0 || aStatus.indexOf("Permanent Sheet Added") !== -1 || eSub === aSubClean || eFull.indexOf(aSubClean) !== -1 || aFullClean.indexOf(eFull) !== -1 || eSub === eTask) {
              existingMatch = exItem;
              break;
            }
          }
        }

        if (existingMatch) {
          // Enrich existing permanent sheet task with any missing media/SOP from Adhoc_Tasks, without creating a duplicate card!
          if ((!existingMatch.refPhoto || existingMatch.refPhoto === "No Photo") && aPhotos && aPhotos !== "No Photo") {
            existingMatch.refPhoto = aPhotos;
          }
          if (!existingMatch.sopVideo && aVidRaw) {
            existingMatch.sopVideo = aVidRaw;
          }
          continue;
        }

        // Also dedupe multiple identical rows inside Adhoc_Tasks itself
        var adhocDedupeKey = fType + "|" + aFullClean + "|" + cleanDedupeKey(aDead);
        if (seenAdhocKeys[adhocDedupeKey]) continue;
        seenAdhocKeys[adhocDedupeKey] = true;

        var metaA = getSmartRoleDefaults(roleClean, aDesc, aFreq);
        var aSteps = aSopRaw ? aSopRaw.split(/\r?\n/).map(function(s) { return s.trim(); }).filter(Boolean) : metaA.sopSteps;
        taskList.unshift({
          type: fType,
          task: "[Assigned] " + aDesc,
          subTask: aFreq,
          deadline: aDead || "N/A",
          timeSlot: getTimeSlotFromDeadline(aDead),
          sop: aSopRaw || metaA.sopSteps.join("\n"),
          sopVideo: aVidRaw,
          sopSteps: aSteps,
          goodSample: metaA.goodSample,
          goodPhoto: "",
          badSample: metaA.badSample,
          badPhoto: "",
          troubleshoot: metaA.troubleshoot,
          checklist: metaA.checklist,
          refPhoto: aPhotos,
          sourceSheet: "Adhoc_Tasks",
          status: "Pending ⏳"
        });
      }
    }
  }

  // 5.5 SHADOW TASKS COVERAGE (If today any primary staff is absent and this staff is their active shadow)
  if (!skipShadow && staffClean) {
    try {
      var coveredList = getPrimaryStaffCoveredTodayBy(staffClean, ss);
      var nowShadow = new Date();
      for (var cs = 0; cs < coveredList.length; cs++) {
        var absStaff = coveredList[cs];
        var absRole = getStaffRoleByName(absStaff);
        var absTasks = getTasksForRole(absRole, absStaff, true) || [];
        for (var at = 0; at < absTasks.length; at++) {
          var orig = absTasks[at];
          if (!isRoutineDueTodayServer(orig.deadline, orig.type, nowShadow)) continue;
          // Shallow clone with [Shadow: Primary] prefix so completions & points credit 100% to the Shadow
          var cloned = {};
          Object.keys(orig).forEach(function(k) { cloned[k] = orig[k]; });
          cloned.origTaskName = orig.task;
          cloned.task = "[Shadow: " + absStaff + "] " + String(orig.task || "").replace(/^\[assigned\]\s*/i, "");
          cloned.isShadow = true;
          cloned.shadowFor = absStaff;
          cloned.status = "Pending ⏳";
          cloned.isDone = false;
          cloned.proofUrl = "";
          taskList.push(cloned);
        }
      }
    } catch(shErr) { Logger.log("Shadow task merge error: " + shErr); }
  }

  // 6. SYNCHRONIZE WITH LIVE SUBMISSIONS (TODAY FOR DAILY, THIS WEEK FOR WEEKLY, THIS MONTH FOR MONTHLY)
  taskList = syncTaskListWithSubmissions(taskList, staffClean || roleClean);
  taskList = sortTasksChronologicallyBackend(taskList);

  return taskList;
}


// =====================================================================
// 📌 SYNC ROUTINE TASK LIST WITH LIVE SUBMISSIONS
// Matches Daily (today), Weekly (this week), Monthly (this month) tasks
// Ensures submitted tasks STAY COMPLETED upon page refresh!
// =====================================================================
function getBackendTaskSortMs(item, baseNow) {
  var now = baseNow || new Date();
  var deadStr = item && item.deadline ? String(item.deadline).trim() : "";
  var parsed = parseDeadlineToDate(deadStr, now);
  if (parsed && !isNaN(parsed.getTime())) return parsed.getTime();
  // Fallback for tasks with missing deadline: place at end of current day
  return new Date(now.getFullYear(), now.getMonth(), now.getDate(), 23, 59, 59).getTime();
}

function sortTasksChronologicallyBackend(list) {
  if (!list || list.length <= 1) return list;
  var now = new Date();
  var decorated = list.map(function(item, idx) {
    var st = String(item.status || "");
    var isDone = Boolean(item.isDone) || st.indexOf("Uploaded") !== -1 || st.indexOf("Completed") !== -1 || st.indexOf("Skipped") !== -1;
    return { item: item, idx: idx, isDone: isDone, sortMs: getBackendTaskSortMs(item, now) };
  });
  decorated.sort(function(a, b) {
    if (a.isDone !== b.isDone) return a.isDone ? 1 : -1;
    if (a.sortMs !== b.sortMs) return a.sortMs - b.sortMs;
    return a.idx - b.idx;
  });
  return decorated.map(function(d) { return d.item; });
}

function extractSubmissionPhotoUrl(rawFormula, rawVal) {
  var f = rawFormula ? rawFormula.toString().trim() : "";
  var v = rawVal ? rawVal.toString().trim() : "";
  var m = f.match(/=HYPERLINK\("([^"]+)"/i) || f.match(/(https?:\/\/[^\s",)]+)/i) || v.match(/=HYPERLINK\("([^"]+)"/i) || v.match(/(https?:\/\/[^\s",)]+)/i);
  return m ? m[1] : "";
}

function syncTaskListWithSubmissions(taskList, staffName) {
  if (!taskList || taskList.length === 0 || !staffName) return taskList;

  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var subSheet = ss.getSheetByName("Task_Submissions");
    if (!subSheet || subSheet.getLastRow() <= 1) return taskList;

    var subRange = subSheet.getDataRange();
    var subData = subRange.getValues();
    var subFormulas = [];
    try { subFormulas = subRange.getFormulas(); } catch(e) {}
    var tz = Session.getScriptTimeZone();
    var now = new Date();
    var todayStr = Utilities.formatDate(now, tz, "yyyy-MM-dd");
    var todayDateStr = Utilities.formatDate(now, tz, "dd-MMM");

    var dayOfWeek = now.getDay();
    var diffToMon = (dayOfWeek === 0 ? -6 : 1) - dayOfWeek;
    var startOfWeek = new Date(now.getFullYear(), now.getMonth(), now.getDate() + diffToMon, 0, 0, 0, 0);

    var currYear = now.getFullYear();
    var currMonth = now.getMonth();

    var sClean = staffName.toString().trim().toLowerCase();

    var dailySubmissions = {};
    var weeklySubmissions = {};
    var monthlySubmissions = {};

    function cleanTaskKey(str) {
      return (str || "").toString().toLowerCase().replace(/[^a-z0-9]/g, "");
    }

    function parseSubmissionDate(rawDate) {
      if (!rawDate) return { dateStr: "", dateObj: null };
      if (rawDate instanceof Date && !isNaN(rawDate.getTime())) {
        return {
          dateStr: Utilities.formatDate(rawDate, tz, "yyyy-MM-dd"),
          dateObj: rawDate
        };
      }
      if (typeof rawDate === "string") {
        var mIso = rawDate.match(/^(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})/);
        if (mIso) {
          var y = mIso[1];
          var mo = mIso[2].length === 1 ? ("0" + mIso[2]) : mIso[2];
          var d = mIso[3].length === 1 ? ("0" + mIso[3]) : mIso[3];
          var dObj = new Date(parseInt(y, 10), parseInt(mo, 10) - 1, parseInt(d, 10));
          return {
            dateStr: y + "-" + mo + "-" + d,
            dateObj: isNaN(dObj.getTime()) ? null : dObj
          };
        }
        var parsed = new Date(rawDate);
        if (!isNaN(parsed.getTime())) {
          return {
            dateStr: Utilities.formatDate(parsed, tz, "yyyy-MM-dd"),
            dateObj: parsed
          };
        }
      }
      return { dateStr: "", dateObj: null };
    }

    for (var i = subData.length - 1; i >= 1; i--) {
      var rowStaff = subData[i][1] ? subData[i][1].toString().trim().toLowerCase() : "";
      var rowRole = subData[i][2] ? subData[i][2].toString().trim().toLowerCase() : "";
      if (!rowStaff && !rowRole) continue;

      var isStaffMatch = (rowStaff === sClean || rowStaff.replace(/\s+/g, "") === sClean.replace(/\s+/g, "") || rowStaff.includes(sClean) || sClean.includes(rowStaff) || rowRole === sClean);
      if (!isStaffMatch) continue;

      var parsed = parseSubmissionDate(subData[i][0]);
      var subDateStr = parsed.dateStr;
      var subDateObj = parsed.dateObj;
      if (!subDateStr) continue;

      var status = subData[i][8] ? subData[i][8].toString().trim() : "";
      var isDoneStatus = (status.indexOf("Uploaded") !== -1 || status.indexOf("Completed") !== -1 || status.indexOf("Skipped") !== -1);
      if (!isDoneStatus) continue;

      // 🌙 DAILY RESET AT MIDNIGHT (12:00 AM):
      // Only submissions executed TODAY (calendar date in IST) count as completed for Daily tasks.
      // Once midnight passes (12:00 AM), todayStr increments and yesterday submissions are NOT counted,
      // allowing Daily tasks to automatically reset to Pending for the new day!
      var isToday = (subDateStr === todayStr) || (status.indexOf(todayDateStr) !== -1);

      // Weekly & Monthly resets (Monday midnight and 1st of month midnight)
      var isThisWeek = subDateObj ? (subDateObj >= startOfWeek) : (subDateStr >= Utilities.formatDate(startOfWeek, tz, "yyyy-MM-dd"));
      var isThisMonth = subDateObj ? (subDateObj.getFullYear() === currYear && subDateObj.getMonth() === currMonth) : (subDateStr.indexOf(Utilities.formatDate(now, tz, "yyyy-MM")) === 0);

      var subTask = subData[i][4] ? subData[i][4].toString().trim() : "";
      var subSubTask = subData[i][5] ? subData[i][5].toString().trim() : "";
      var rawLink = subData[i][9] ? subData[i][9].toString().trim() : "";
      var rawFormula = (subFormulas[i] && subFormulas[i][9]) ? subFormulas[i][9].toString().trim() : "";
      var submitTime = subData[i][7] ? subData[i][7].toString().trim() : "";

      var photoUrl = extractSubmissionPhotoUrl(rawFormula, rawLink);

      var subEntry = {
        status: status,
        photoUrl: photoUrl,
        submitTime: submitTime,
        date: subDateStr
      };

      var wasAssignedTag = /^\[assigned\]\s*/i.test(subTask);
      var rawNoAssigned = subTask.replace(/^\[assigned\]\s*/i, "");
      var cTask = cleanTaskKey(rawNoAssigned);
      var cAssignedParent = wasAssignedTag ? cleanTaskKey(rawNoAssigned.split(/\s+-\s+/)[0]) : "";
      var cSub = cleanTaskKey(subSubTask);
      var isDistinctSub = cSub && cSub !== cTask && cSub !== "actionrequired";

      function storeInMap(mapObj) {
        if (cTask && isDistinctSub) {
          mapObj[cTask + "__" + cSub] = subEntry;
          if (cAssignedParent && (cSub === "daily" || cSub === "weekly" || cSub === "monthly" || cSub === "dailytask")) {
            // Preserve today's submission submitted via former [Assigned] duplicate onto unified personal sheet parent
            if (!mapObj["ASSIGNED_PARENT__" + cAssignedParent]) mapObj["ASSIGNED_PARENT__" + cAssignedParent] = subEntry;
          }
        } else if (cTask && !isDistinctSub) {
          mapObj[cTask] = subEntry;
          mapObj[cTask + "__" + cTask] = subEntry;
        } else if (cSub) {
          mapObj[cSub] = subEntry;
        }
      }

      if (isToday) storeInMap(dailySubmissions);
      if (isThisWeek) storeInMap(weeklySubmissions);
      if (isThisMonth) storeInMap(monthlySubmissions);
    }

    for (var t = 0; t < taskList.length; t++) {
      var item = taskList[t];
      var type = (item.type || "Daily").toLowerCase();

      var targetMap = dailySubmissions;
      if (type.indexOf("week") !== -1) targetMap = weeklySubmissions;
      else if (type.indexOf("month") !== -1) targetMap = monthlySubmissions;

      var itemTask = cleanTaskKey((item.task || "").replace(/^\[assigned\]\s*/i, ""));
      var itemSub = cleanTaskKey(item.subTask);
      var hasDistinctSub = itemSub && itemSub !== itemTask && itemSub !== "actionrequired";

      var matched = null;
      if (hasDistinctSub) {
        // Strict match: Distinct subtask must match exact parentTask + subTask pair (or migrated [Assigned] parent fallback)
        matched = targetMap[itemTask + "__" + itemSub] || targetMap["ASSIGNED_PARENT__" + itemTask] || null;
      } else {
        // Standalone task without distinct subtasks matches exact composite or parent task key
        matched = targetMap[itemTask + "__" + itemTask] || targetMap[itemTask] || targetMap["ASSIGNED_PARENT__" + itemTask] || null;
      }

      if (matched) {
        item.status = matched.status;
        item.isDone = true;
        if (matched.photoUrl) item.proofUrl = matched.photoUrl;
        if (matched.submitTime) item.submitTime = matched.submitTime;
      }
    }
  } catch(e) {
    Logger.log("syncTaskListWithSubmissions error: " + e);
  }

  return taskList;
}

function setupStaffTaskSheet(targetName, roleName) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetName = targetName.trim();
  var sheet = ss.getSheetByName(sheetName);
  
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  }

  // Set formatted headers
  var headers = [
    "Frequency", "Task Name", "SubTask / Item", "Deadline", "Shift Time Slot",
    "Points", "Step-by-Step SOP (Text)", "Good Sample (Text)", "Good Sample Photo URL",
    "Bad Sample / Mistake (Text)", "Bad Sample Photo URL", "Troubleshoot (Help if Stuck)",
    "Reference Form Photo URL", "Training Video URL"
  ];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.getRange(1, 1, 1, headers.length)
       .setBackground("#1f6feb")
       .setFontColor("#ffffff")
       .setFontWeight("bold")
       .setHorizontalAlignment("center");
  sheet.setFrozenRows(1);

  // If newly created or empty, add role baseline rows
  if (sheet.getLastRow() <= 1) {
    var rLower = (roleName || "").toLowerCase();
    var rows = [];

    if (rLower.includes("account")) {
      rows.push([
        "Daily", "Cash Book ka hissab dena", "Physical Cash Count & Denomination", "07:00 PM", "Closing", 10,
        "1. Physical cash drawer mein sabhi notes & coins ko denomination-wise count karein (500x, 200x, 100x).\n2. Kal ke closing balance aur cash book se match karein.\n3. Din ke sabhi cash vouchers (Receipts & Payments) entry check karein.\n4. Net Physical Cash aur Book Balance 100% tally hone par hi register photo click karein.",
        "Clear, unblurred photo jisme: Date, Opening Cash, Denomination Tally, Total Receipts, Total Payments aur Net Cash clearly visible ho.",
        "https://images.unsplash.com/photo-1554224155-8d04cb21cd6c?w=600&auto=format&fit=crop&q=80",
        "Sirf total amount ka rough paper scribble, dhundli photo, ya cash physical count kiye bina submit karna.",
        "https://images.unsplash.com/photo-1584433144859-1fc3ab64a957?w=600&auto=format&fit=crop&q=80",
        "Agar cash mein farq (discrepancy) aaye toh pehle last 3 payment vouchers check karein aur turant Owner ko report karein. Skip na karein.",
        "https://images.unsplash.com/photo-1450133064473-71024230f91b?w=600&auto=format&fit=crop&q=80",
        "https://www.youtube.com/watch?v=dQw4w9WgXcQ"
      ]);
      rows.push([
        "Daily", "EOD report bhejna", "Final Day Reconciliation & Summary", "07:00 PM", "Closing", 10,
        "1. Din bhar ki sabhi sale, collection aur expense entries close karein.\n2. Day-end summary report ERP se generate karein.\n3. Summary verify karke photo upload karein aur WhatsApp par send karein.",
        "Verified ERP summary photo with matching date and zero unposted vouchers.",
        "",
        "Half-screen photo ya bina verify kiye pending entries chhod kar report bhejna.",
        "",
        "System sync delay ho toh internet restart karein aur backup spreadsheet se number verify karein.",
        "",
        ""
      ]);
      rows.push([
        "Daily", "Daily Reports", "Sales Report", "11:00 AM", "Morning", 10,
        "1. ERP mein Sales Register open karein.\n2. Aaj ki total billing aur counter-wise breakup review karein.\n3. Report export ya screenshot lekar upload karein.",
        "Full sales report showing counter totals and date.",
        "",
        "Incomplete counter list or yesterday's date.",
        "",
        "ERP login issue ho toh admin se password reset karwayein.",
        "",
        ""
      ]);
      rows.push([
        "Daily", "Daily Reports", "Stock Report", "11:00 AM", "Morning", 10,
        "1. Warehouse inventory valuation screen open karein.\n2. Negative stock ya zero stock alert list check karein.\n3. Summary upload karein.",
        "Clean stock valuation summary.",
        "",
        "Missing category filters.",
        "",
        "Physical stock se mismatch ho toh Store Manager se coordinate karein.",
        "",
        ""
      ]);
      rows.push([
        "Daily", "Daily Reports", "Razorpay Report", "11:00 AM", "Morning", 10,
        "1. Razorpay merchant dashboard login karein.\n2. Captured payments vs settled amount tally karein.\n3. Settlement screenshot upload karein.",
        "Merchant dashboard showing total settled volume and UTR references.",
        "",
        "Unsettled or pending transaction ignored.",
        "",
        "Settlement on-hold ho toh Razorpay support ticket check karein.",
        "",
        ""
      ]);
      rows.push([
        "Daily", "Daily Reports", "Outstanding report", "11:00 AM", "Morning", 10,
        "1. Debtors aging report run karein (>30 days overdue).\n2. Top 10 overdue parties ko highlight karein.\n3. Recovery update note karein.",
        "Full debtors aging summary with party-wise dues.",
        "",
        "Old cached report without today's receipts.",
        "",
        "Party dispute par Sales Boy se collection follow-up mangein.",
        "",
        ""
      ]);
      rows.push([
        "Daily", "Daily Reports", "Kelock Report", "11:00 AM", "Morning", 10,
        "1. Kelock account ledger reconcile karein.\n2. Debit-Credit balance verify karein.\n3. Confirmation screenshot attach karein.",
        "Matched ledger balance statement.",
        "",
        "Unreconciled journal entry.",
        "",
        "Discrepancy ho toh invoice bills re-verify karein.",
        "",
        ""
      ]);
    } else {
      rows.push([
        "Daily", "Morning Shift Setup", "Priority Verification", "10:00 AM", "Morning", 10,
        "1. Review today's task list.\n2. Prepare tools and workspace.\n3. Confirm starting status.",
        "Complete opening checklist verified.", "", "Skipping setup or late start.", "",
        "Contact supervisor if material or access is blocked.", "", ""
      ]);
      rows.push([
        "Daily", "Shift Closing & EOD", "Day End Wrap Up", "07:00 PM", "Closing", 10,
        "1. Clean workspace.\n2. Submit pending tasks.\n3. Send WhatsApp EOD report.",
        "Accurate EOD report submitted before 07:00 PM.", "", "Leaving without sending EOD report.", "",
        "Notify group if working overtime.", "", ""
      ]);
    }

    sheet.getRange(2, 1, rows.length, headers.length).setValues(rows);
    sheet.autoResizeColumns(1, headers.length);
  }

  return { success: true, sheetName: sheetName, message: "Sheet '" + sheetName + "' ready for task management!" };
}



// =====================================================================
// 📦 9-STAGE LIVE ORDER PROCESSING & 1-HOUR SLA ENGINE
// =====================================================================
var ORDER_PROCESSING_API_URL = "https://script.google.com/macros/s/AKfycbyXHJaFTSkjwu6C8ze4czs2Q42NQsgzjW814j8OLA7ztMXTW-nqmh2gkpjebmdSW4YJjA/exec";

var ORDER_STAGE_NAMES = [
  "Balance Check",                // Step 1: Accountant
  "WhatsApp 1 (Confirmation)",    // Step 2: CRM
  "Processed (Stock)",            // Step 3: Store Manager
  "Invoiced",                     // Step 4: Accountant
  "Dispatched",                   // Step 5: Store Manager
  "Logistics Allocation",         // Step 6: Store Manager
  "Delivery Comms (Call/WA)",     // Step 7: CRM
  "Delivered",                    // Step 8: Store Manager / Delivery
  "Final Call (Rating)"           // Step 9: CRM
];

var ORDER_STAGE_ROLES = [
  "Accountant",     // Step 1
  "CRM",            // Step 2
  "Store Manager",  // Step 3
  "Accountant",     // Step 4
  "Store Manager",  // Step 5
  "Store Manager",  // Step 6
  "CRM",            // Step 7
  "Store Manager",  // Step 8
  "CRM"             // Step 9
];

function fetchLiveOrderPipeline() {
  try {
    var options = {
      method: "post",
      contentType: "text/plain",
      payload: JSON.stringify({ action: "getOrders", staffName: "CEO" }),
      muteHttpExceptions: true,
      followRedirects: true
    };
    var response = UrlFetchApp.fetch(ORDER_PROCESSING_API_URL, options);
    var json = JSON.parse(response.getContentText());
    if (json && json.status === "success" && json.data && Array.isArray(json.data)) {
      return json.data;
    }
  } catch(e) {
    Logger.log("Order App API fetch error: " + e.toString());
  }

  // Fallback to local Orders sheet
  return getLocalOrdersFallback();
}

function getLocalOrdersFallback() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Orders");
  if (!sheet) return [];
  var data = sheet.getDataRange().getValues();
  var list = [];
  var tz = Session.getScriptTimeZone();
  var todayStr = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd");

  for (var i = 1; i < data.length; i++) {
    var rawDate = data[i][0];
    if (!rawDate) continue;
    var dStr = Utilities.formatDate(new Date(rawDate), tz, "yyyy-MM-dd");
    if (dStr !== todayStr) continue;

    var orderId = data[i][1] ? data[i][1].toString().trim() : "";
    var shopName = data[i][2] ? data[i][2].toString().trim() : "";
    var items = data[i][4] ? data[i][4].toString().trim() : "";
    var status = data[i][8] ? data[i][8].toString().trim() : "";

    if (orderId !== "") {
      list.push({
        orderId: orderId,
        shopName: shopName,
        items: items,
        date: Utilities.formatDate(new Date(rawDate), tz, "yyyy-MM-dd HH:mm:ss"),
        completedStages: (status.indexOf("Completed") !== -1 ? 9 : 2),
        stageUrls: [],
        paymentMode: "PREPAID"
      });
    }
  }
  return list;
}

function parseOrderDateString(dateStr, fallbackDate) {
  if (!dateStr) return fallbackDate;
  try {
    var d = new Date(dateStr);
    if (!isNaN(d.getTime())) return d;
  } catch(e) {}
  return fallbackDate;
}

function getEnrichedOrderPipeline() {
  var rawOrders = fetchLiveOrderPipeline();
  if (!rawOrders || !Array.isArray(rawOrders)) return [];

  var now = new Date();
  var tz = Session.getScriptTimeZone();
  var enriched = [];

  for (var i = 0; i < rawOrders.length; i++) {
    var o = rawOrders[i];
    if (!o || !o.orderId) continue;

    var completed = Number(o.completedStages || 0);
    var isFullyCompleted = (completed >= 9);
    var currentStageNum = isFullyCompleted ? 9 : (completed + 1);
    var currentStageName = isFullyCompleted ? "Fully Completed" : ORDER_STAGE_NAMES[completed];
    var currentAssignedRole = isFullyCompleted ? "Completed" : ORDER_STAGE_ROLES[completed];

    // Stage entry timestamp
    var stageEnteredTime = now;
    if (completed === 0) {
      stageEnteredTime = parseOrderDateString(o.date, now);
    } else if (o.stageUrls && o.stageUrls[completed - 1]) {
      var prevCell = String(o.stageUrls[completed - 1]);
      var tsMatch = prevCell.match(/TIMESTAMP:\s*([^\n|]+)/i);
      if (tsMatch) {
        stageEnteredTime = parseOrderDateString(tsMatch[1].trim(), now);
      } else {
        stageEnteredTime = parseOrderDateString(o.date, now);
      }
    } else {
      stageEnteredTime = parseOrderDateString(o.date, now);
    }

    // 1-Hour SLA Deadline (+60 mins)
    var deadlineTime = new Date(stageEnteredTime.getTime() + 60 * 60 * 1000);
    var diffMs = deadlineTime.getTime() - now.getTime();
    var remainingMins = Math.round(diffMs / 60000);
    var isOverdue = (!isFullyCompleted && remainingMins < 0);
    var overdueMins = isOverdue ? Math.abs(remainingMins) : 0;

    // Proof photo URLs
    var stageProof = "";
    if (o.stageUrls && Array.isArray(o.stageUrls)) {
      stageProof = o.stageUrls.filter(function(u){ return u && String(u).indexOf("http") !== -1; }).join(" , ");
    }

    enriched.push({
      orderId: o.orderId,
      shopName: o.shopName || o.dealerName || "Dealer",
      phone: o.dealerPhone || o.phone || "",
      items: o.items || "Order Items",
      orderDate: Utilities.formatDate(stageEnteredTime, tz, "dd MMM, hh:mm a"),
      dateRaw: o.date,
      paymentMode: o.paymentMode || "PREPAID",
      completedStages: completed,
      currentStageNum: currentStageNum,
      currentStageName: currentStageName,
      assignedRole: currentAssignedRole,
      isFullyCompleted: isFullyCompleted,
      isOverdue: isOverdue,
      remainingMinutes: remainingMins,
      overdueMinutes: overdueMins,
      slaDeadlineText: Utilities.formatDate(deadlineTime, tz, "hh:mm a"),
      slaDeadlineEpoch: deadlineTime.getTime(),
      proofUrls: stageProof,
      stageUrls: o.stageUrls || []
    });
  }

  // Sort: Incomplete orders first, and newest orders (Today's fresh orders) right at the top!
  enriched.sort(function(a, b) {
    if (a.isFullyCompleted !== b.isFullyCompleted) return a.isFullyCompleted ? 1 : -1;
    var timeA = a.dateRaw ? new Date(a.dateRaw).getTime() : 0;
    var timeB = b.dateRaw ? new Date(b.dateRaw).getTime() : 0;
    return timeB - timeA;
  });

  return enriched;
}

function getOrdersForRole(role, staffName) {
  var allEnriched = getEnrichedOrderPipeline();
  var roleClean = role ? role.toString().trim().toLowerCase() : "";

  // 7:00 PM Dispatch Cut-off calculations
  var now = new Date();
  var cutoffDate = new Date(now.getFullYear(), now.getMonth(), now.getDate(), 19, 0, 0, 0);
  var cutoffDiffMins = Math.round((cutoffDate.getTime() - now.getTime()) / 60000);
  var cutoffStatus = {
    cutoffTime: "07:00 PM",
    remainingMins: cutoffDiffMins,
    isPassed: cutoffDiffMins < 0
  };

  // Management, CEO, Admin, MIS, and Manager oversee all pipeline orders
  if (roleClean === "owner" || roleClean === "ceo" || roleClean === "admin" || roleClean === "mis" || roleClean === "manager") {
    return {
      cutoff: cutoffStatus,
      orders: allEnriched
    };
  }

  var filtered = allEnriched.filter(function(o) {
    if (o.isFullyCompleted) return false;
    var assignedLower = o.assignedRole.toLowerCase();

    if (roleClean === "accountant") {
      return assignedLower === "accountant";
    }
    if (roleClean === "store manager") {
      return assignedLower === "store manager";
    }
    if (roleClean === "crm" || roleClean === "smm") {
      return assignedLower === "crm" || assignedLower === "smm";
    }
    return assignedLower === roleClean;
  });

  return {
    cutoff: cutoffStatus,
    orders: filtered
  };
}

function getLiveOrdersForManager() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Orders"); 
  if (!sheet) return [];
  var data = sheet.getDataRange().getValues();
  var allOrders = [];
  var todayStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");
  
  for (var i = 1; i < data.length; i++) {
    var rawDate = data[i][0];
    if (!rawDate) continue;
    var orderDateStr = Utilities.formatDate(new Date(rawDate), Session.getScriptTimeZone(), "yyyy-MM-dd");
    if (orderDateStr !== todayStr) continue;
    
    var orderId = data[i][1] ? data[i][1].toString().trim() : "";
    var shopName = data[i][2] ? data[i][2].toString().trim() : "";
    var items = data[i][4] ? data[i][4].toString().trim() : "";
    var status = data[i][8] ? data[i][8].toString().trim() : ""; 
    if (orderId !== "") {
      allOrders.push({ rowIndex: i + 1, orderId: orderId, shopName: shopName, items: items, orderTime: "N/A", status: status || "Pending ⏳" });
    }
  }
  return allOrders;
}

function confirmOrderCompleted(rowIndex) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Orders");
  if (sheet) {
    var submitTimeString = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "hh:mm a"); 
    var newStatus = "Completed ✅ (" + submitTimeString + ")";
    sheet.getRange(rowIndex, 9).setValue(newStatus);
    return { success: true, status: newStatus };
  }
  return { success: false };
}

function getOrCreatePhotoFolder() {
  var folderName = "ERP_Task_Photos";
  var folders = DriveApp.getFoldersByName(folderName);
  if (folders.hasNext()) return folders.next();
  return DriveApp.createFolder(folderName);
}

function savePhotoLocallyToDrive(base64Data, mimeType, fileName) {
  if (!base64Data || !fileName) throw new Error("Missing photo data");
  var folder = getOrCreatePhotoFolder();
  var cleanB64 = String(base64Data).replace(/^data:image\/[a-zA-Z0-9+.-]+;base64,/, "");
  var blob = Utilities.newBlob(Utilities.base64Decode(cleanB64), mimeType || "image/jpeg", fileName);
  var file = folder.createFile(blob);
  try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch(e) {}
  return file.getUrl();
}

var DRIVE_RELAY_WEBAPP_URL = "https://script.google.com/macros/s/AKfycbxp8swIa2WzUe2FbRcskp80QCF6Y76pEIYAVqUDT8HQ8lZ-j668ogyKX74Y06QMJFnZ/exec";

function savePhotoToDriveSafe(base64Data, mimeType, fileName) {
  if (!base64Data || !fileName) return "";
  try {
    return savePhotoLocallyToDrive(base64Data, mimeType, fileName);
  } catch (localErr) {
    // Fallback relay to Drive-authorized Task-App Web App when Master Bridge lacks Drive OAuth scope
    try {
      var resp = UrlFetchApp.fetch(DRIVE_RELAY_WEBAPP_URL, {
        method: "post",
        contentType: "text/plain;charset=utf-8",
        payload: JSON.stringify({
          action: "uploadPhotoToDrive",
          base64Data: base64Data,
          mimeType: mimeType || "image/jpeg",
          fileName: fileName
        }),
        muteHttpExceptions: true
      });
      var txt = resp.getContentText();
      var parsed = JSON.parse(txt);
      if (parsed && parsed.success && parsed.url) {
        return parsed.url;
      }
    } catch (relayErr) {}
    return "";
  }
}

// 📌 ASSIGN TASK WITH MULTIPLE PHOTOS & SEAMLESS DAILY/WEEKLY/MONTHLY/EXTRA SUPPORT
// =====================================================================
// 📌 CEO TASK ASSIGNMENT: PERMANENT GOOGLE SHEET SCHEDULE WRITER
// Writes Daily, Weekly & Monthly tasks permanently to the staff's 14-col sheet
// =====================================================================
function assignTaskPermanently(assigneeInfo, taskTypeVal, taskName, subTask, deadlineStr, timeSlot, sopText, photoArray, priority, videoUrl) {
  if (!assigneeInfo || assigneeInfo.includes("----")) return "Error: Kripya valid staff ya team chunein!";
  if (!taskName || taskName.trim() === "") return "Error: Kripya task ka naam bharein!";

  var cleanName = assigneeInfo.replace("🏢 Team: ", "").replace("👤 ", "").replace("👥 ", "").trim();
  var isAllStaff = assigneeInfo.includes("👥 All Staff") || cleanName.toLowerCase() === "all staff" || cleanName.toLowerCase() === "all";
  var isTeam = assigneeInfo.includes("🏢 Team: ");
  if (!isAllStaff && (isExcludedSalesRole(cleanName) || (!isTeam && isExcludedSalesRole(getStaffRoleByName(cleanName))))) {
    return "Error: Salesman / Sales Boy ke liye Task App active nahi hai!";
  }
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  // 1. Save reference photos to Drive if any (uses pre-uploaded URL, local DriveApp, or Task-App Drive relay)
  var photoUrls = [];
  if (photoArray && photoArray.length > 0) {
    for (var p = 0; p < photoArray.length; p++) {
      var pItem = photoArray[p];
      if (pItem && pItem.url && String(pItem.url).indexOf("http") === 0) {
        photoUrls.push(String(pItem.url).trim());
      } else if (pItem && pItem.base64Data && pItem.fileName) {
        var savedUrl = savePhotoToDriveSafe(pItem.base64Data, pItem.mimeType || "image/jpeg", pItem.fileName);
        if (savedUrl) photoUrls.push(savedUrl);
      }
    }
  }
  var photoLinksString = photoUrls.length > 0 ? photoUrls.join(" , ") : "No Photo";

    var tLower = (taskTypeVal || "").toLowerCase().replace(/[-_]/g, " ").trim();
  var freqClean = "Extra (One Time)";
  if (tLower.includes("daily") && !tLower.includes("one time") && !tLower.includes("extra") && !tLower.includes("adhoc")) freqClean = "Daily";
  else if (tLower.includes("weekly")) freqClean = "Weekly";
  else if (tLower.includes("monthly")) freqClean = "Monthly";
  else freqClean = "Extra (One Time)";

  // Build 14-Column permanent row for the staff's personal sheet
  var smartDefaults = getSmartRoleDefaults(isTeam ? cleanName : getStaffRoleByName(cleanName), taskName, subTask);
  var finalSop = (sopText && sopText.trim() !== "") ? sopText.trim() : smartDefaults.sopSteps.join("\n");
  var finalSlot = (timeSlot && timeSlot.trim() !== "") ? timeSlot.trim() : getTimeSlotFromDeadline(deadlineStr);
  var finalVideoUrl = (videoUrl && String(videoUrl).trim() !== "") ? String(videoUrl).trim() : "";

  var newRow = [
    freqClean,                                                    // 1. Frequency (Daily, Weekly, Monthly)
    taskName.trim(),                                              // 2. Task Name
    (subTask || taskName).trim(),                                 // 3. SubTask / Item
    deadlineStr.trim(),                                           // 4. Deadline
    finalSlot,                                                    // 5. Shift Time Slot
    10,                                                           // 6. Points
    finalSop,                                                     // 7. Step-by-Step SOP
    smartDefaults.goodSample || "Verified clean entry with unblurred photo / document matching exact figures.", // 8. Good Sample
    "",                                                           // 9. Good Photo URL
    smartDefaults.badSample || "Incomplete execution, delay past deadline, or blurry/empty proof.",             // 10. Bad Sample
    "",                                                           // 11. Bad Photo URL
    smartDefaults.troubleshoot || "Agar koi issue ya discrepancy aaye toh supervisor ya CEO ko report karein.", // 12. Troubleshoot
    photoLinksString,                                             // 13. Reference Form Photo URL
    finalVideoUrl                                                 // 14. Training Video URL
  ];

  function appendToTargetSheet(sheetName, roleForHeaders) {
    if (!sheetName) return;
    var sh = ss.getSheetByName(sheetName);
    if (!sh) {
      setupStaffTaskSheet(sheetName, roleForHeaders || sheetName);
      sh = ss.getSheetByName(sheetName);
    }
    if (sh) {
      sh.appendRow(newRow);
    }
  }

  var targetsAppended = [];

  if (isAllStaff) {
    var masterSheet = ss.getSheetByName("staff master");
    if (masterSheet) {
      var mData = masterSheet.getDataRange().getValues();
      for (var m = 1; m < mData.length; m++) {
        var sName = mData[m][1] ? mData[m][1].toString().trim() : "";
        var sRole = mData[m][5] ? mData[m][5].toString().trim() : (mData[m][4] ? mData[m][4].toString().trim() : "Staff");
        var rLow = sRole.toLowerCase();
        if (sName && rLow !== "owner" && rLow !== "ceo" && rLow !== "admin" && !isExcludedSalesRole(sRole)) {
          appendToTargetSheet(sName, sRole);
          if (targetsAppended.indexOf(sName) === -1) targetsAppended.push(sName);
        }
      }
    }
  } else if (isTeam) {
    appendToTargetSheet(cleanName, cleanName);
    targetsAppended.push("Team: " + cleanName);

    var masterSheet = ss.getSheetByName("staff master");
    if (masterSheet) {
      var mData = masterSheet.getDataRange().getValues();
      for (var m = 1; m < mData.length; m++) {
        var sName = mData[m][1] ? mData[m][1].toString().trim() : "";
        var sRole = mData[m][5] ? mData[m][5].toString().trim() : (mData[m][4] ? mData[m][4].toString().trim() : "Staff");
        if (sName && sRole.toLowerCase() === cleanName.toLowerCase()) {
          var existingSh = ss.getSheetByName(sName);
          if (existingSh) {
            existingSh.appendRow(newRow);
            if (targetsAppended.indexOf(sName) === -1) targetsAppended.push(sName);
          }
        }
      }
    }
  } else {
    var staffRole = getStaffRoleByName(cleanName);
    appendToTargetSheet(cleanName, staffRole);
    targetsAppended.push(cleanName);
  }

  // Audit log and tracking in Adhoc_Tasks sheet
  try {
    var adhocSheet = ss.getSheetByName("Adhoc_Tasks");
    if (!adhocSheet) {
      adhocSheet = ss.insertSheet("Adhoc_Tasks");
      adhocSheet.appendRow(["Assign Date", "Staff Name", "Task Description", "Deadline", "Status", "Reference Photo", "Task Frequency", "Step-by-Step SOP", "Training Video URL", "Assigned By"]);
    }
    var adhocStatus = (freqClean === "Extra (One Time)") ? "Pending ⏳" : "Permanent Sheet Added ✅";
    if (isAllStaff) {
      for (var a = 0; a < targetsAppended.length; a++) {
        adhocSheet.appendRow([new Date(), targetsAppended[a], taskName + (subTask ? " - " + subTask : ""), deadlineStr, adhocStatus, photoLinksString, freqClean, finalSop, finalVideoUrl, "CEO / Admin"]);
      }
    } else {
      adhocSheet.appendRow([new Date(), cleanName, taskName + (subTask ? " - " + subTask : ""), deadlineStr, adhocStatus, photoLinksString, freqClean, finalSop, finalVideoUrl, "CEO / Admin"]);
    }
  } catch(e) {}

  return "✅ " + freqClean + " task permanently added to Google Sheet (" + targetsAppended.join(", ") + ")! 🚀";
}

function assignAdhocTask(assigneeInfo, taskTypeVal, taskDesc, deadline, photoArray) {
  return assignTaskPermanently(assigneeInfo, taskTypeVal, taskDesc, "", deadline, "", "", photoArray, "Normal");
}

// 📌 STAFF-TO-STAFF ONE-TIME TASK ASSIGNMENT (Allowed for ALL non-Sales-Boy staff)
function assignOneTimeTaskByStaff(assignerName, assigneeInfo, taskTitle, problemDetail, deadlineStr, photoArray, videoUrl) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var cleanAssigner = String(assignerName || "").trim();
  if (!cleanAssigner) return { success: false, message: "❌ Assigner identity missing!" };

  var assignerRole = getStaffRoleByName(cleanAssigner);
  var roleLow = String(assignerRole || "").toLowerCase().trim();
  if (roleLow === "sales boy" || roleLow === "sales") {
    return { success: false, message: "❌ Sales Boy role ko task assign karne ki permission nahi hai." };
  }

  if (!assigneeInfo || assigneeInfo.includes("----")) {
    return { success: false, message: "❌ Kripya valid staff ya team chunein!" };
  }
  var cleanTitle = String(taskTitle || "").trim();
  if (!cleanTitle) {
    return { success: false, message: "❌ Kripya task / problem ka title bharein!" };
  }

  var targetName = String(assigneeInfo).replace("🏢 Team: ", "").replace("👤 ", "").replace("👥 ", "").trim();
  var isOtTeam = String(assigneeInfo).indexOf("🏢 Team:") !== -1;
  if (isExcludedSalesRole(targetName) || (!isOtTeam && isExcludedSalesRole(getStaffRoleByName(targetName)))) {
    return { success: false, message: "❌ Salesman / Sales Boy ko task assign nahi kiya ja sakta." };
  }
  if (!targetName || targetName.toLowerCase() === "all" || targetName.toLowerCase() === "all staff") {
    return { success: false, message: "❌ Kripya kisi ek colleague ya specific team ko chunein." };
  }

  // Save reference problem photos if any
  var photoUrls = [];
  if (photoArray && photoArray.length > 0) {
    for (var p = 0; p < photoArray.length; p++) {
      var pItem = photoArray[p];
      if (pItem && pItem.url && String(pItem.url).indexOf("http") === 0) {
        photoUrls.push(String(pItem.url).trim());
      } else if (pItem && pItem.base64Data && pItem.fileName) {
        var savedUrl = savePhotoToDriveSafe(pItem.base64Data, pItem.mimeType || "image/jpeg", pItem.fileName);
        if (savedUrl) photoUrls.push(savedUrl);
      }
    }
  }
  var photoLinksString = photoUrls.length > 0 ? photoUrls.join(" , ") : "No Photo";
  var cleanDetail = String(problemDetail || "").trim();
  var fullDesc = cleanDetail ? (cleanTitle + " - " + cleanDetail) : cleanTitle;
  var cleanDeadline = (deadlineStr && String(deadlineStr).trim() !== "") ? String(deadlineStr).trim() : "Jald";
  var finalSop = cleanDetail
    ? ("1. Problem / Requirement padhein: " + cleanDetail + "\n2. Kaam complete karke clear proof photo click karein.\n3. " + cleanAssigner + " ko confirm karein.")
    : ("1. Task requirement check karein.\n2. Issue solve karke clear proof photo upload karein.");
  var finalVideoUrl = (videoUrl && String(videoUrl).trim() !== "") ? String(videoUrl).trim() : "";
  var assignedByLabel = cleanAssigner + " (" + assignerRole + ")";

  var adhocSheet = ss.getSheetByName("Adhoc_Tasks");
  if (!adhocSheet) {
    adhocSheet = ss.insertSheet("Adhoc_Tasks");
    adhocSheet.appendRow(["Assign Date", "Staff Name", "Task Description", "Deadline", "Status", "Reference Photo", "Task Frequency", "Step-by-Step SOP", "Training Video URL", "Assigned By"]);
  } else {
    try {
      var hCols = Math.max(adhocSheet.getLastColumn(), 10);
      var hRow = adhocSheet.getRange(1, 1, 1, hCols).getValues()[0];
      if (!String(hRow[7] || "").trim()) adhocSheet.getRange(1, 8).setValue("Step-by-Step SOP");
      if (!String(hRow[8] || "").trim()) adhocSheet.getRange(1, 9).setValue("Training Video URL");
      if (!String(hRow[9] || "").trim()) adhocSheet.getRange(1, 10).setValue("Assigned By");
    } catch(e) {}
  }

  adhocSheet.appendRow([
    new Date(),
    targetName,
    fullDesc,
    cleanDeadline,
    "Pending ⏳",
    photoLinksString,
    "Extra (One Time)",
    finalSop,
    finalVideoUrl,
    assignedByLabel
  ]);

  return {
    success: true,
    message: "✅ One-Time Task '" + cleanTitle + "' safely " + targetName + " ko bhej diya gaya hai! Unke ⚡ One-Time tab me turant dikhega."
  };
}

// Fetch One-Time tasks assigned BY this staff member so they can track status
function getTasksAssignedByStaff(assignerName) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Adhoc_Tasks");
  if (!sheet || sheet.getLastRow() <= 1 || !assignerName) return [];
  var data = sheet.getDataRange().getValues();
  var cleanMe = String(assignerName).toLowerCase().trim();
  var tz = Session.getScriptTimeZone();
  var sent = [];

  for (var i = data.length - 1; i >= 1; i--) {
    var assignedByRaw = (data[i].length > 9 && data[i][9]) ? String(data[i][9]).trim() : "";
    if (!assignedByRaw) continue;
    var assignedByNameOnly = assignedByRaw.replace(/\s*\([^)]*\)\s*$/, "").toLowerCase().trim();
    if (assignedByNameOnly !== cleanMe && assignedByRaw.toLowerCase().indexOf(cleanMe) === -1) continue;

    var rawDate = data[i][0];
    var dateStr = "";
    try {
      if (rawDate) {
        var d = new Date(rawDate);
        dateStr = !isNaN(d.getTime()) ? Utilities.formatDate(d, tz, "dd MMM yyyy, hh:mm a") : String(rawDate).replace(/\s*GMT.*/i, "").trim();
      }
    } catch(e) {}

    sent.push({
      date: dateStr,
      assignedTo: data[i][1] ? String(data[i][1]).trim() : "",
      task: data[i][2] ? String(data[i][2]).trim() : "",
      deadline: data[i][3] ? String(data[i][3]).replace(/\s*GMT.*/i, "").trim() : "Jald",
      status: data[i][4] ? String(data[i][4]).trim() : "Pending ⏳",
      photos: data[i][5] ? String(data[i][5]).trim() : "",
      videoUrl: (data[i].length > 8 && data[i][8]) ? String(data[i][8]).trim() : ""
    });
    if (sent.length >= 40) break;
  }
  return sent;
}

// 📌 FETCH ONLY EXTRA (ONE TIME) TASKS FOR EXTRA TASKS TAB
function getAdhocTasksForStaff(staffName, skipShadow) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var tasks = [];
  var role = String(getStaffRoleByName(staffName)).toLowerCase().trim();
  var name = String(staffName).toLowerCase().trim();
  var tz = Session.getScriptTimeZone();
  var todayDateStr = Utilities.formatDate(new Date(), tz, "dd-MMM");
  var seenKeys = {};

  // Build a map of ALL submitted / completed one-time tasks for this staff member
  var completedMap = {};
  var subSheet = ss.getSheetByName("Task_Submissions");
  if (subSheet && subSheet.getLastRow() > 1) {
    var subData = subSheet.getDataRange().getValues();
    for (var s = 1; s < subData.length; s++) {
      var sStaff = String(subData[s][1] || "").toLowerCase().trim();
      var sStatus = String(subData[s][8] || "").toLowerCase();
      var isDoneSub = sStatus.includes("upload") || sStatus.includes("complet") || sStatus.includes("skip");
      if (sStaff === name && isDoneSub) {
        var sTask = String(subData[s][4] || "").toLowerCase().replace(/[^a-z0-9]/g, "");
        var sSub = String(subData[s][5] || "").toLowerCase().replace(/[^a-z0-9]/g, "");
        var sFinalStatus = String(subData[s][8] || "Uploaded ✅");
        if (sTask) completedMap[sTask] = sFinalStatus;
        if (sSub) completedMap[sSub] = sFinalStatus;
        if (sTask || sSub) completedMap[sTask + sSub] = sFinalStatus;
      }
    }
  }

  // A. Search Adhoc_Tasks Sheet (Pure Read-Only - Never delete or mutate sheet rows)
  var sheet = ss.getSheetByName("Adhoc_Tasks");
  if (sheet && sheet.getLastRow() > 1) {
    var data = sheet.getDataRange().getValues();
    var adhocHeaders = data[0].map(function(h) { return String(h || "").toLowerCase().trim(); });
    var adhocVidCol = 8;
    for (var av = 0; av < adhocHeaders.length; av++) {
      if (adhocHeaders[av].includes("video") || adhocHeaders[av].includes("youtube")) { adhocVidCol = av; break; }
    }
    for (var i = data.length - 1; i >= 1; i--) {
      var rawAssignDate = data[i][0];
      var rawAssignee = String(data[i][1] || "").toLowerCase().trim();
      var taskDesc = String(data[i][2] || "").trim();
      var deadline = data[i][3] ? data[i][3].toString().replace(/\s*GMT.*/i, '').trim() : "";
      var status = String(data[i][4] || "Pending ⏳").trim();
      var refPhoto = String(data[i][5] || "");
      var freq = String(data[i][6] || "Extra (One Time)").trim();

      var fLower = freq.toLowerCase().replace(/[-_]/g, " ").trim();
      var isOneTime = fLower.includes("extra") || fLower.includes("one time") || fLower === "" || fLower === "adhoc";
      if (!isOneTime) continue;
      if (taskDesc === "") continue;

      var isMatch = false;
      if (rawAssignee === name || rawAssignee === role || rawAssignee.replace("team: ", "").trim() === role || rawAssignee === "all" || rawAssignee === "everyone" || rawAssignee === "all staff") { isMatch = true; }
      else if (rawAssignee !== "" && name !== "") { if (rawAssignee.includes(name) || name.includes(rawAssignee)) isMatch = true; }

      if (!isMatch) continue;

      var taskKey = taskDesc.toLowerCase().replace(/[^a-z0-9]/g, "");
      var key = taskDesc.toLowerCase() + "|" + deadline.toLowerCase();
      if (seenKeys[key]) continue;
      seenKeys[key] = true;

      // Check if task is completed
      var isDone = status.toLowerCase().includes("upload") || status.toLowerCase().includes("complet") || status.toLowerCase().includes("skip");
      if (!isDone && completedMap[taskKey]) {
        isDone = true;
        status = completedMap[taskKey];
      }

      var assignDateStr = "";
      var assignDateObj = null;
      if (rawAssignDate) {
        try {
          assignDateObj = new Date(rawAssignDate);
          if (!isNaN(assignDateObj.getTime())) {
            assignDateStr = Utilities.formatDate(assignDateObj, tz, "dd MMM yyyy, hh:mm a");
          } else {
            assignDateStr = rawAssignDate.toString().replace(/\s*GMT.*/i, '').trim();
          }
        } catch(e) {
          assignDateStr = rawAssignDate.toString().replace(/\s*GMT.*/i, '').trim();
        }
      }

      // Format deadline cleanly
      var cleanDeadline = deadline;
      if (deadline) {
        try {
          var dObj = new Date(deadline);
          if (!isNaN(dObj.getTime())) {
            cleanDeadline = Utilities.formatDate(dObj, tz, "dd MMM yyyy, hh:mm a");
          }
        } catch(e) {}
      }

      // Split task title and subtask detail if concatenated with " - "
      var taskTitle = taskDesc;
      var subTaskDetail = "";
      if (taskDesc.indexOf(" - ") !== -1) {
        var sParts = taskDesc.split(/\s+-\s+(.+)/);
        taskTitle = sParts[0].trim();
        subTaskDetail = (sParts[1] || "").trim();
      }

      var rawSop = data[i][7] ? String(data[i][7]).trim() : "";
      var rawVideo = (adhocVidCol !== -1 && adhocVidCol < data[i].length && data[i][adhocVidCol]) ? String(data[i][adhocVidCol]).trim() : "";
      if (rawVideo !== "" && rawVideo.indexOf("http") === -1 && adhocVidCol !== -1) {
        try {
          var rtAdhocVid = sheet.getRange(i + 1, adhocVidCol + 1).getRichTextValue().getLinkUrl();
          if (rtAdhocVid) rawVideo = rtAdhocVid.trim();
        } catch(e) {}
      }
      
      // Cross-check personal staff sheet for SOP & Video URL if missing in Adhoc_Tasks
      if (!rawSop || rawSop.indexOf("Task ki di gayi deadline") !== -1 || !rawVideo) {
        try {
          var checkSh = ss.getSheetByName(staffName);
          if (checkSh && checkSh.getLastRow() >= 2) {
            var cData = checkSh.getDataRange().getValues();
            var cVidIdx = 13;
            var cHead = cData[0].map(function(h) { return String(h || "").toLowerCase().trim(); });
            for (var ch = 0; ch < cHead.length; ch++) {
              if (cHead[ch].includes("video") || cHead[ch].includes("youtube")) { cVidIdx = ch; break; }
            }
            var normDesc = taskDesc.toLowerCase().replace(/[^a-z0-9]/g, "");
            var normTitle = taskTitle.toLowerCase().replace(/[^a-z0-9]/g, "");

            for (var cr = 1; cr < cData.length; cr++) {
              var cTaskRaw = String(cData[cr][1] || "").trim();
              var cSubRaw = String(cData[cr][2] || "").trim();
              var cSop = String(cData[cr][6] || "").trim();
              var cVid = (cVidIdx < cData[cr].length && cData[cr][cVidIdx]) ? String(cData[cr][cVidIdx]).trim() : "";

              var normCTask = cTaskRaw.toLowerCase().replace(/[^a-z0-9]/g, "");
              var normCSub = cSubRaw.toLowerCase().replace(/[^a-z0-9]/g, "");
              var normCombo = (normCTask + normCSub);

              var isSheetRowMatch = false;
              if (normCTask && (normCTask === normDesc || normCTask === normTitle)) isSheetRowMatch = true;
              else if (normCSub && (normCSub === normDesc || normCSub === normTitle)) isSheetRowMatch = true;
              else if (normDesc && (normCTask.indexOf(normDesc) !== -1 || normDesc.indexOf(normCTask) !== -1)) isSheetRowMatch = true;
              else if (normTitle && (normCTask.indexOf(normTitle) !== -1 || normCombo.indexOf(normTitle) !== -1)) isSheetRowMatch = true;

              if (isSheetRowMatch) {
                if ((!rawSop || rawSop.indexOf("Task ki di gayi deadline") !== -1) && cSop && cSop.indexOf("Task ki di gayi deadline") === -1) {
                  rawSop = cSop;
                  if (!subTaskDetail && cSubRaw && normCSub !== normCTask) {
                    subTaskDetail = cSubRaw;
                  }
                }
                if (!rawVideo && cVid) rawVideo = cVid;
                if (rawSop && rawVideo) break;
              }
            }
          }
        } catch(e) {}
      }

      var sopSteps = [];
      if (rawSop) {
        sopSteps = rawSop.split(/\r?\n/).map(function(s) { return s.trim(); }).filter(Boolean);
      } else {
        var sMeta = getSmartRoleDefaults(role, taskTitle, subTaskDetail);
        sopSteps = sMeta.sopSteps || [];
        rawSop = sopSteps.join("\n");
      }

      var assignedByVal = (data[i].length > 9 && data[i][9]) ? String(data[i][9]).trim() : "";
      tasks.push({
        index: i,
        assignDate: assignDateStr,
        assignedBy: assignedByVal,
        task: taskTitle,
        subTask: subTaskDetail,
        deadline: cleanDeadline,
        status: status,
        refPhoto: refPhoto,
        sop: rawSop,
        sopVideo: rawVideo,
        sopSteps: sopSteps,
        sourceSheet: "Adhoc_Tasks",
        isCompleted: isDone
      });
    }
  }

  // B. Pick up any Extra (One Time) rows entered directly into personal sheet (Pure Read-Only)
  try {
    var pSheet = ss.getSheetByName(staffName);
    if (pSheet && pSheet.getLastRow() >= 2) {
      var pData = pSheet.getDataRange().getValues();
      var pHeaders = pData[0].map(function(h) { return String(h || "").toLowerCase().trim(); });
      var pVidCol = 13;
      for (var pv = 0; pv < pHeaders.length; pv++) {
        if (pHeaders[pv].includes("video") || pHeaders[pv].includes("youtube")) { pVidCol = pv; break; }
      }
      for (var r = 1; r < pData.length; r++) {
        var rFreq = String(pData[r][0] || "").toLowerCase().trim();
        if (rFreq.includes("extra") || rFreq.includes("one time") || rFreq.includes("adhoc")) {
          var tN = String(pData[r][1] || "").trim();
          var sI = String(pData[r][2] || "").trim();
          var itmDesc = tN + (sI && sI.toLowerCase() !== tN.toLowerCase() ? " - " + sI : "");
          var itmKey = itmDesc.toLowerCase().replace(/[^a-z0-9]/g, "");
          var dL = pData[r][3] ? pData[r][3].toString().replace(/\s*GMT.*/i, '').trim() : "Jald";
          var rP = pData[r][12] ? String(pData[r][12]).trim() : "";
          var pK = itmDesc.toLowerCase() + "|" + dL.toLowerCase();

          if (!seenKeys[pK] && itmDesc !== "") {
            seenKeys[pK] = true;
            var isPDone = completedMap[itmKey] ? true : false;
            var pRaw = pData[r][6] ? String(pData[r][6]).trim() : "";
            var pSteps = [];
            if (pRaw) {
              pSteps = pRaw.split(/\r?\n/).map(function(s) { return s.trim(); }).filter(Boolean);
            } else {
              var pM = getSmartRoleDefaults(role, itmDesc, "");
              pSteps = pM.sopSteps || [];
              pRaw = pSteps.join("\n");
            }
            var pVideo = (pVidCol < pData[r].length && pData[r][pVidCol]) ? String(pData[r][pVidCol]).trim() : "";
            if (pVideo !== "" && pVideo.indexOf("http") === -1) {
              try {
                var rtPVid = pSheet.getRange(r + 1, pVidCol + 1).getRichTextValue().getLinkUrl();
                if (rtPVid) pVideo = rtPVid.trim();
              } catch(e) {}
            }
            var subDetail = (sI && sI.toLowerCase() !== tN.toLowerCase()) ? sI : "";
            tasks.push({
              index: -(r + 1),
              assignDate: todayDateStr,
              task: tN,
              subTask: subDetail,
              deadline: dL,
              status: isPDone ? (completedMap[itmKey] || "Uploaded ✅") : "Pending ⏳",
              refPhoto: rP,
              sop: pRaw,
              sopVideo: pVideo,
              sopSteps: pSteps,
              sourceSheet: staffName,
              isCompleted: isPDone
            });
          }
        }
      }
    }
  } catch(e) {}

  // Shadow One-Time Tasks for absent primary staff covered today
  if (!skipShadow && staffName) {
    try {
      var coveredAdhocList = getPrimaryStaffCoveredTodayBy(staffName, ss);
      for (var ca = 0; ca < coveredAdhocList.length; ca++) {
        var absPName = coveredAdhocList[ca];
        var absAdhocs = getAdhocTasksForStaff(absPName, true) || [];
        for (var ai = 0; ai < absAdhocs.length; ai++) {
          var aOrig = absAdhocs[ai];
          var shTitle = "[Shadow: " + absPName + "] " + aOrig.task;
          var shKey = shTitle.toLowerCase().replace(/[^a-z0-9]/g, "");
          var shadowSubStatus = completedMap[shKey] || "";
          var shadowIsDone = Boolean(shadowSubStatus);
          if (aOrig.isCompleted && !shadowIsDone) continue;
          var aClone = {};
          Object.keys(aOrig).forEach(function(k) { aClone[k] = aOrig[k]; });
          aClone.origTaskName = aOrig.task;
          aClone.task = shTitle;
          aClone.isShadow = true;
          aClone.shadowFor = absPName;
          aClone.status = shadowIsDone ? shadowSubStatus : "Pending ⏳";
          aClone.isCompleted = shadowIsDone;
          tasks.push(aClone);
        }
      }
    } catch(shAdErr) {}
  }

  return tasks;
}

// 📌 CEO ADMIN: GET DETAILED STAFF PROGRESS & ADHOC REPORT
function getStaffProgressReport(staffName) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var cleanName = String(staffName || "").replace("👤 ", "").trim();
  var role = getStaffRoleByName(cleanName);
  var scores = getStaffScoresBreakdown(cleanName);
  
  var routine = [];
  try {
    routine = getTasksForRole(role, cleanName);
  } catch(e) { routine = []; }
  
  var adhoc = [];
  try {
    adhoc = getAdhocTasksForStaff(cleanName);
    if (adhoc && adhoc.length > 0) {
      var subSheetAd = ss.getSheetByName("Task_Submissions");
      if (subSheetAd && subSheetAd.getLastRow() > 1) {
        var subRgAd = subSheetAd.getDataRange();
        var subValsAd = subRgAd.getValues();
        var subFormsAd = [];
        try { subFormsAd = subRgAd.getFormulas(); } catch(e) {}
        var sAdClean = cleanName.toLowerCase();
        var proofMapAd = {};
        for (var kAd = subValsAd.length - 1; kAd >= 1; kAd--) {
          var rStAd = String(subValsAd[kAd][1] || "").trim().toLowerCase();
          if (!rStAd || (rStAd !== sAdClean && rStAd.indexOf(sAdClean) === -1 && sAdClean.indexOf(rStAd) === -1)) continue;
          var pUrlAd = extractSubmissionPhotoUrl(subFormsAd[kAd] && subFormsAd[kAd][9], subValsAd[kAd][9]);
          if (!pUrlAd) continue;
          var tAd = String(subValsAd[kAd][4] || "").replace(/^\[assigned\]\s*/i, "").toLowerCase().replace(/[^a-z0-9]/g, "");
          var subTAd = String(subValsAd[kAd][5] || "").toLowerCase().replace(/[^a-z0-9]/g, "");
          if (tAd && !proofMapAd[tAd]) proofMapAd[tAd] = pUrlAd;
          if (subTAd && !proofMapAd[tAd + subTAd]) proofMapAd[tAd + subTAd] = pUrlAd;
        }
        for (var aIdx = 0; aIdx < adhoc.length; aIdx++) {
          if (adhoc[aIdx].proofUrl) continue;
          var aKey = String(adhoc[aIdx].task || "").replace(/^\[assigned\]\s*/i, "").toLowerCase().replace(/[^a-z0-9]/g, "");
          if (aKey && proofMapAd[aKey]) adhoc[aIdx].proofUrl = proofMapAd[aKey];
        }
      }
    }
  } catch(e) { if (!adhoc) adhoc = []; }

  return {
    name: cleanName,
    role: role,
    scores: scores,
    routine: routine,
    adhoc: adhoc
  };
}

function getAllAdhocHistory() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Adhoc_Tasks");
  if(!sheet) return [];
  var data = sheet.getDataRange().getValues();
  var history = [];
  var start = Math.max(1, data.length - 150);
  
  for(var i = data.length - 1; i >= start; i--) {
    var rawDate = data[i][0];
    var dateStr = rawDate ? rawDate.toString().replace(/\s*GMT.*/i, '').trim() : "";
    try {
      if(rawDate) {
        var d = new Date(rawDate);
        if(!isNaN(d.getTime())) { dateStr = Utilities.formatDate(d, Session.getScriptTimeZone(), "dd MMM yyyy, hh:mm a"); }
      }
    } catch(e) {}
    
    var taskDesc = data[i][2] ? data[i][2].toString().trim() : "";
    if (taskDesc === "") continue; 

    history.push({
      date: dateStr,
      assignedTo: data[i][1] ? data[i][1].toString() : "",
      task: taskDesc,
      deadline: data[i][3] ? data[i][3].toString().replace(/\s*GMT.*/i, '').trim() : "",
      status: data[i][4] ? data[i][4].toString() : "",
      photos: data[i][5] ? data[i][5].toString() : "",
      freq: data[i][6] ? data[i][6].toString() : "Extra"
    });
  }
  return history;
}

function parseDeadlineToDate(deadlineStr, baseDate) {
  if (!deadlineStr || deadlineStr === "N/A" || deadlineStr === "Jald") return null;
  var now = baseDate || new Date();
  var cleanedStr = String(deadlineStr).replace(/^(?:mon|tue|wed|thu|fri|sat|sun)[a-z]*\s+[a-z]{3}\s+\d{1,2}\s+1899\s+/i, "").trim();
  var lower = cleanedStr.toLowerCase().trim();

  var hrs = 19;
  var mins = 0;
  var timeMatch = lower.match(/(\d{1,2}):(\d{2})\s*(am|pm)?/i);
  if (timeMatch) {
    hrs = parseInt(timeMatch[1], 10);
    mins = parseInt(timeMatch[2], 10);
    var ampm = timeMatch[3] ? timeMatch[3].toUpperCase() : "";
    if (ampm === "PM" && hrs < 12) hrs += 12;
    if (ampm === "AM" && hrs === 12) hrs = 0;
  }

  // Weekly Day Check (e.g., Monday, Every Monday)
  var daysMap = { sunday: 0, monday: 1, tuesday: 2, wednesday: 3, thursday: 4, friday: 5, saturday: 6 };
  for (var day in daysMap) {
    if (lower.indexOf(day) !== -1) {
      var targetDay = daysMap[day];
      var curDay = now.getDay();
      var diff = targetDay - curDay;
      if (diff < 0) diff += 7;
      return new Date(now.getFullYear(), now.getMonth(), now.getDate() + diff, hrs, mins, 0);
    }
  }

  // Monthly Date Check (e.g., 1st, 5th of Month, 25th)
  var strWithoutTime = lower.replace(/(\d{1,2}):(\d{2})\s*(am|pm)?/i, '').replace(/(\d{1,2})\s*(am|pm)/i, '').trim();
  var dateMatch = strWithoutTime.match(/(\d{1,2})(?:st|nd|rd|th)?(?:\s*of\s*month)?/i);
  if (dateMatch && (lower.indexOf("month") !== -1 || lower.indexOf("st") !== -1 || lower.indexOf("nd") !== -1 || lower.indexOf("rd") !== -1 || lower.indexOf("th") !== -1 || !isNaN(Number(strWithoutTime.split(/[,\s]/)[0])))) {
    var targetDateNum = parseInt(dateMatch[1], 10);
    if (targetDateNum >= 1 && targetDateNum <= 31) {
      var curDateNum = now.getDate();
      var targetMonth = now.getMonth();
      var targetYear = now.getFullYear();
      if (curDateNum > targetDateNum) {
        targetMonth++;
        if (targetMonth > 11) { targetMonth = 0; targetYear++; }
      }
      return new Date(targetYear, targetMonth, targetDateNum, hrs, mins, 0);
    }
  }

  // Direct ISO / Full Date Check
  if (lower.indexOf("-") !== -1 && (lower.indexOf("202") !== -1 || lower.indexOf("t") !== -1)) {
    var d = new Date(deadlineStr);
    if (!isNaN(d.getTime())) return d;
  }

  // Fallback to today at parsed time
  return new Date(now.getFullYear(), now.getMonth(), now.getDate(), hrs, mins, 0);
}

function isTaskOnTime(deadlineStr, submitDateObj) {
  if (!deadlineStr || deadlineStr === "N/A" || deadlineStr === "Jald") return true; 
  try {
    var targetDate = parseDeadlineToDate(deadlineStr, submitDateObj);
    if (!targetDate) return true;
    return submitDateObj.getTime() <= targetDate.getTime();
  } catch(e) { return true; }
}

// =====================================================================
// 📌 CEO CONTACT & NOTIFICATION CONFIGURATION
// =====================================================================
function getCeoContactInfo() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ceo = {
    name: "Yash Barlota",
    email: "",
    phone: ""
  };

  try {
    var masterSheet = ss.getSheetByName("staff master");
    if (masterSheet) {
      var data = masterSheet.getDataRange().getValues();
      for (var i = 1; i < data.length; i++) {
        var row = data[i];
        var name = row[1] ? row[1].toString().trim() : "";
        var role = row[5] ? row[5].toString().trim() : (row[4] ? row[4].toString().trim() : "");
        var phone = row[2] ? row[2].toString().trim() : "";
        
        var rLow = role.toLowerCase();
        var nLow = name.toLowerCase();
        if (rLow === "owner" || rLow === "ceo" || rLow === "admin" || nLow.indexOf("yash") !== -1 || nLow.indexOf("barlota") !== -1) {
          if (name) ceo.name = name;
          if (phone) ceo.phone = phone;
          
          for (var c = 0; c < row.length; c++) {
            var val = row[c] ? row[c].toString().trim() : "";
            if (val.indexOf("@") !== -1 && val.indexOf(".") !== -1) {
              ceo.email = val;
              break;
            }
          }
          break;
        }
      }
    }
  } catch(e) {
    Logger.log("getCeoContactInfo error: " + e);
  }

  // Fallback to active/effective Google Script user email
  if (!ceo.email) {
    try {
      var eff = Session.getEffectiveUser().getEmail();
      if (eff && eff.indexOf("@") !== -1) ceo.email = eff;
    } catch(e) {}
  }
  if (!ceo.email) {
    try {
      var act = Session.getActiveUser().getEmail();
      if (act && act.indexOf("@") !== -1) ceo.email = act;
    } catch(e) {}
  }

  return ceo;
}

// =====================================================================
// 📌 CEO LIVE COMPLETED TASKS FEED (TODAY'S ACTIVITY STREAM)
// =====================================================================
function getCeoCompletedTasksFeed(limitOrMode, targetDateStr) {
  var isCustomDate = (String(limitOrMode || "").toLowerCase() === "custom" && targetDateStr);
  var maxLimit = (typeof limitOrMode === "number" && limitOrMode > 0) ? limitOrMode : 250;
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Task_Submissions");
  if (!sheet || sheet.getLastRow() <= 1) return [];

  var range = sheet.getDataRange();
  var data = range.getValues();
  var formulas = [];
  try { formulas = range.getFormulas(); } catch(e) {}
  var tz = Session.getScriptTimeZone();
  var now = new Date();
  var todayStr = Utilities.formatDate(now, tz, "yyyy-MM-dd");
  var yesterdayDate = new Date(now.getFullYear(), now.getMonth(), now.getDate() - 1);
  var yesterdayStr = Utilities.formatDate(yesterdayDate, tz, "yyyy-MM-dd");

  var dow = now.getDay();
  var diffToMon = (dow === 0 ? -6 : 1) - dow;
  var startThisWeek = new Date(now.getFullYear(), now.getMonth(), now.getDate() + diffToMon, 0, 0, 0, 0);
  var startLastWeek = new Date(startThisWeek.getTime() - (7 * 24 * 60 * 60 * 1000));
  var startThisWeekStr = Utilities.formatDate(startThisWeek, tz, "yyyy-MM-dd");
  var startLastWeekStr = Utilities.formatDate(startLastWeek, tz, "yyyy-MM-dd");

  var list = [];

  for (var i = data.length - 1; i >= 1; i--) {
    var rawDate = data[i][0];
    if (!rawDate) continue;
    var subDate = (rawDate instanceof Date) ? rawDate : new Date(rawDate);
    if (isNaN(subDate.getTime())) continue;

    var dateStr = Utilities.formatDate(subDate, tz, "yyyy-MM-dd");
    if (isCustomDate) {
      if (dateStr !== targetDateStr) continue;
    } else {
      // Default feed includes Today + Yesterday + This Week + Last Week (stopped once older than Last Week start)
      if (dateStr < startLastWeekStr) {
        if (list.length > 0) break;
        else continue;
      }
    }

    var isToday = (dateStr === todayStr);
    var isYesterday = (dateStr === yesterdayStr);
    var isThisWeek = (dateStr >= startThisWeekStr && dateStr <= todayStr);
    var isLastWeek = (dateStr >= startLastWeekStr && dateStr < startThisWeekStr);

    var staffName = data[i][1] ? data[i][1].toString().trim() : "Staff";
    var role = data[i][2] ? data[i][2].toString().trim() : "Staff";
    if (isExcludedSalesRole(role)) continue;
    var taskType = data[i][3] ? data[i][3].toString().trim() : "Daily";
    var task = data[i][4] ? data[i][4].toString().trim() : "";
    var subTask = data[i][5] ? data[i][5].toString().trim() : "";
    var deadline = data[i][6] ? formatTimeFriendly(data[i][6]) : "";
    var submitTime = data[i][7] ? formatTimeFriendly(data[i][7]) : Utilities.formatDate(subDate, tz, "hh:mm a");
    var status = data[i][8] ? data[i][8].toString().trim() : "";
    var rawLink = data[i][9] ? data[i][9].toString().trim() : "";
    var rawFormula = (formulas[i] && formulas[i][9]) ? formulas[i][9].toString().trim() : "";
    var points = parseFloat(data[i][10]) || 0;

    var photoUrl = extractSubmissionPhotoUrl(rawFormula, rawLink);
    var shortDate = Utilities.formatDate(subDate, tz, "dd MMM (EEE)");
    var dateLabel = isToday ? (shortDate + " • Aaj (Today)") : (isYesterday ? (shortDate + " • Kal (Yesterday)") : shortDate);

    list.push({
      submitTimestamp: Utilities.formatDate(subDate, tz, "yyyy-MM-dd HH:mm:ss"),
      dateKey: dateStr,
      dateLabel: dateLabel,
      timeDisplay: submitTime,
      isToday: isToday,
      isYesterday: isYesterday,
      isThisWeek: isThisWeek,
      isLastWeek: isLastWeek,
      staffName: staffName,
      role: role,
      taskType: taskType,
      task: task,
      subTask: subTask,
      deadline: deadline,
      status: status,
      points: points,
      isOnTime: (points >= 10),
      isSkipped: (status.toLowerCase().indexOf("skip") !== -1),
      photoUrl: photoUrl,
      proofLabel: rawLink,
      hasPhoto: Boolean(photoUrl)
    });

    if (list.length >= maxLimit) break;
  }

  return list;
}

function submitTaskWithProof(staffName, role, taskType, taskName, subTask, deadline, base64Data, mimeType, fileName, isAdhoc, adhocIndex, actionType) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var now = new Date();
  var dateStr = Utilities.formatDate(now, Session.getScriptTimeZone(), "dd-MMM");
  var submitTimeString = Utilities.formatDate(now, Session.getScriptTimeZone(), "hh:mm a"); 
  var fullDateTime = Utilities.formatDate(now, Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");

  var statusPrefix = "Uploaded ✅";
  var hyperlinkFormula = "No Image";
  var pointsEarned = 0; 
  var fileUrl = "";

  // Mandatory Proof Photo Enforcement
  if (actionType !== "Skip" && actionType !== true) {
    if (!base64Data || !fileName || base64Data.toString().trim() === "") {
      return {
        success: false,
        status: "Proof Required ⚠️",
        pointsEarned: 0,
        message: "⚠️ Task submission ke liye proof photo upload karna mandatory hai!"
      };
    }
  }

  if (actionType === "Skip" || actionType === true) {
      statusPrefix = "Skipped ⏭️"; hyperlinkFormula = "Skipped (No Photo)"; pointsEarned = 0; 
  }

  if (base64Data && fileName && actionType !== "Skip" && actionType !== "Complete") {
    var rawStr = String(base64Data);
    var uploadedProofUrl = (rawStr.indexOf("PREUPLOADED_URL:") === 0)
      ? rawStr.replace("PREUPLOADED_URL:", "").trim()
      : savePhotoToDriveSafe(base64Data, mimeType, fileName);
    if (uploadedProofUrl) {
      fileUrl = uploadedProofUrl;
      hyperlinkFormula = '=HYPERLINK("' + fileUrl + '", "📷 View Photo")';
      statusPrefix = "Uploaded ✅";
    }
  }

  var onTime = false;
  if (actionType !== "Skip" && actionType !== true) {
    pointsEarned = 5; 
    if (isTaskOnTime(deadline, now)) { pointsEarned += 5; onTime = true; }
  }

  var finalStatusDisplay = statusPrefix + " (" + dateStr + " " + submitTimeString + ")";

  if(isAdhoc === true && adhocIndex !== null && adhocIndex !== undefined) {
    var adhocSheet = ss.getSheetByName("Adhoc_Tasks");
    if(adhocSheet) {
      if (adhocIndex > 0 && adhocIndex + 1 <= adhocSheet.getLastRow()) {
        var strippedTaskCheck = String(taskName || "").replace(/^\[Shadow:[^\]]+\]\s*/i, "").toLowerCase().replace(/[^a-z0-9]/g, "");
        var rowDescCheck = String(adhocSheet.getRange(adhocIndex + 1, 3).getValue() || "").toLowerCase().replace(/[^a-z0-9]/g, "");
        if (!strippedTaskCheck || !rowDescCheck || rowDescCheck.indexOf(strippedTaskCheck) !== -1 || strippedTaskCheck.indexOf(rowDescCheck) !== -1) {
          adhocSheet.getRange(adhocIndex + 1, 5).setValue(finalStatusDisplay);
        }
      } else {
        // Match by staff and task description
        var aData = adhocSheet.getDataRange().getValues();
        var sClean = String(staffName || "").toLowerCase().trim();
        var tClean = (String(taskName || "") + " " + String(subTask || "")).toLowerCase().replace(/[^a-z0-9]/g, "");
        for (var a = aData.length - 1; a >= 1; a--) {
          var aStaff = String(aData[a][1] || "").toLowerCase().trim();
          var aTask = String(aData[a][2] || "").toLowerCase().replace(/[^a-z0-9]/g, "");
          if ((aStaff === sClean || aStaff === "all staff" || aStaff === "all") && (aTask.includes(tClean) || tClean.includes(aTask))) {
            adhocSheet.getRange(a + 1, 5).setValue(finalStatusDisplay);
            break;
          }
        }
      }
    }

    // Note: Never delete rows from personal sheets (Pure Read-Only preservation)
  }

  var sheet = ss.getSheetByName("Task_Submissions");
  if (!sheet) {
    sheet = ss.insertSheet("Task_Submissions");
    sheet.appendRow(["Submit Timestamp", "Staff Name", "Role", "Task Type", "Task", "Sub Task", "Set Deadline", "Actual Submit Time", "Status", "Proof Image Link", "Points Earned"]);
  }
  
  sheet.appendRow([fullDateTime, staffName, role, taskType, taskName, subTask, deadline, submitTimeString, finalStatusDisplay, hyperlinkFormula, pointsEarned]);
  SpreadsheetApp.flush();

  // 🔔 NOTIFY CEO (Yash Barlota) VIA BACKGROUND EMAIL
  var ceo = getCeoContactInfo();
  if (actionType !== "Skip" && actionType !== true) {
    try {
      var recipientEmails = [];
      if (ceo && ceo.email && ceo.email.indexOf("@") !== -1) recipientEmails.push(ceo.email);
      var effEmail = Session.getEffectiveUser().getEmail();
      if (effEmail && effEmail.indexOf("@") !== -1 && recipientEmails.indexOf(effEmail) === -1) {
        recipientEmails.push(effEmail);
      }

      if (recipientEmails.length > 0) {
        var onTimeBadge = onTime ? "<span style='color:#16a34a; font-weight:bold;'>✅ On-Time (+10 Pts)</span>" : "<span style='color:#d97706; font-weight:bold;'>⚠️ Completed Late (+5 Pts)</span>";
        var photoBox = fileUrl ? 
          ("<div style='margin-top:14px; padding:12px; background:#f8fafc; border-radius:8px; border:1px solid #e2e8f0; text-align:center;'>" +
           "<a href='" + fileUrl + "' target='_blank' style='display:inline-block; padding:9px 18px; background:#2563eb; color:#ffffff; text-decoration:none; border-radius:6px; font-weight:bold; font-size:13px;'>📷 View Uploaded Proof Photo</a>" +
           "</div>") : 
          ("<div style='margin-top:10px; color:#64748b; font-size:12px;'>✓ Direct Completion (Checklist verified)</div>");

        var subject = "🔔 Task Completed: " + staffName + " (" + role + ") - " + taskName;
        var htmlBody = "<div style='font-family:-apple-system,BlinkMacSystemFont,Segoe UI,Roboto,sans-serif; max-width:540px; margin:0 auto; background:#ffffff; border:1px solid #e2e8f0; border-radius:12px; overflow:hidden; box-shadow:0 4px 6px -1px rgba(0,0,0,0.05);'>" +
          "<div style='background:#0f172a; padding:16px 20px; color:#ffffff;'>" +
            "<div style='font-size:11px; text-transform:uppercase; letter-spacing:1px; color:#94a3b8; font-weight:bold;'>Yash Marketing ERP • Task Completion Alert</div>" +
            "<div style='font-size:18px; font-weight:bold; margin-top:4px;'>Task Completed By Staff ✅</div>" +
          "</div>" +
          "<div style='padding:20px;'>" +
            "<div style='margin-bottom:14px; padding-bottom:12px; border-bottom:1px solid #f1f5f9;'>" +
              "<div style='font-size:16px; font-weight:bold; color:#0f172a;'>👤 " + staffName + " <span style='font-size:12px; color:#64748b; font-weight:normal;'>(" + role + ")</span></div>" +
            "</div>" +
            "<table style='width:100%; border-collapse:collapse; font-size:13px; line-height:1.7;'>" +
              "<tr><td style='color:#64748b; padding:4px 0; width:110px;'>📋 Task:</td><td style='color:#0f172a; font-weight:bold; padding:4px 0;'>" + taskName + (subTask ? " <span style='font-weight:normal; color:#475569;'>(" + subTask + ")</span>" : "") + "</td></tr>" +
              "<tr><td style='color:#64748b; padding:4px 0;'>🏷️ Type:</td><td style='color:#0f172a; padding:4px 0;'>" + (taskType || "Daily") + "</td></tr>" +
              "<tr><td style='color:#64748b; padding:4px 0;'>⏰ Deadline:</td><td style='color:#0f172a; padding:4px 0;'>" + (deadline || "Today") + "</td></tr>" +
              "<tr><td style='color:#64748b; padding:4px 0;'>⏱️ Submit Time:</td><td style='color:#0f172a; font-weight:bold; padding:4px 0;'>" + submitTimeString + "</td></tr>" +
              "<tr><td style='color:#64748b; padding:4px 0;'>🏆 Status:</td><td style='padding:4px 0;'>" + onTimeBadge + "</td></tr>" +
            "</table>" +
            photoBox +
            "<div style='margin-top:20px; text-align:center; border-top:1px solid #f1f5f9; padding-top:14px;'>" +
              "<a href='https://yash-marketing-master-app.vercel.app/' target='_blank' style='display:inline-block; padding:10px 20px; background:#0f172a; color:#ffffff; text-decoration:none; border-radius:8px; font-weight:bold; font-size:13px;'>Open CEO Operations Radar 🚀</a>" +
            "</div>" +
          "</div>" +
        "</div>";

        MailApp.sendEmail({
          to: recipientEmails.join(","),
          subject: subject,
          htmlBody: htmlBody
        });
      }
    } catch(mailErr) {
      Logger.log("Email notification error (non-fatal): " + mailErr);
    }
  }

  var typeLow = String(taskType || "").toLowerCase().trim();
  var isOneTimeReturn = (isAdhoc === true) || typeLow.indexOf("ad-hoc") !== -1 || typeLow.indexOf("one-time") !== -1 || typeLow.indexOf("onetime") !== -1;
  var waGroupName = getStaffWhatsappGroupName(staffName, ss);
  return {
    success: true,
    submitTime: submitTimeString,
    status: finalStatusDisplay,
    pointsEarned: pointsEarned,
    isOnTime: onTime,
    taskName: taskName,
    staffName: staffName,
    fileUrl: fileUrl,
    isOneTimeTask: isOneTimeReturn,
    whatsappGroupName: waGroupName,
    ceoPhone: ceo ? ceo.phone : "",
    ceoName: ceo ? ceo.name : "Yash Barlota"
  };
}

function setupPermissions() { DriveApp.getRootFolder(); }

function onOpen() {
  try {
    SpreadsheetApp.getUi()
      .createMenu("🚀 Task App Control")
      .addItem("📋 Setup / Refresh All Staff Task Sheets", "setupAllStaffTaskSheets")
      .addItem("🎥 Add / Verify Video URL Column on All Sheets", "ensureVideoColumnOnAllTaskSheets")
      .addToUi();
  } catch(e) {}
}

function setupAllStaffTaskSheets() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var master = ss.getSheetByName("staff master");
  if (!master) return "staff master sheet nahi mili!";
  var data = master.getDataRange().getValues();
  var count = 0;
  for (var i = 1; i < data.length; i++) {
    var name = data[i][1] ? data[i][1].toString().trim() : "";
    var role = data[i][5] ? data[i][5].toString().trim() : (data[i][4] ? data[i][4].toString().trim() : "Staff");
    if (name && role.toLowerCase() !== "owner" && role.toLowerCase() !== "ceo" && role.toLowerCase() !== "admin") {
      setupStaffTaskSheet(name, role);
      count++;
    }
  }
  ensureVideoColumnOnAllTaskSheets();
  return count + " staff sheets setup / verified successfully!";
}

// Safely ensure every staff/role task sheet & Adhoc_Tasks has a 'Training Video URL' column (Purely additive)
function ensureVideoColumnOnAllTaskSheets() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var allSheets = ss.getSheets();

  // Build set of known staff names & roles from staff master
  var staffOrRoleSet = {};
  var master = ss.getSheetByName("staff master");
  if (master && master.getLastRow() > 1) {
    var mData = master.getDataRange().getValues();
    for (var m = 1; m < mData.length; m++) {
      var sName = mData[m][1] ? mData[m][1].toString().trim().toLowerCase() : "";
      var sRole = mData[m][5] ? mData[m][5].toString().trim().toLowerCase() : (mData[m][4] ? mData[m][4].toString().trim().toLowerCase() : "");
      if (sName) staffOrRoleSet[sName] = true;
      if (sRole) staffOrRoleSet[sRole] = true;
    }
  }
  ["accountant", "sales boy", "sales", "mis", "crm", "store manager", "smm", "sheet3"].forEach(function(r) {
    staffOrRoleSet[r] = true;
  });

  var systemSheets = {
    "password": true, "staff master": true, "task_submissions": true,
    "shift_handovers": true, "attendance": true, "orders": true,
    "order_logs": true, "crm": true, "help_tickets": true,
    "shadow_config": true, "daily_absences": true
  };

  var results = [];

  for (var s = 0; s < allSheets.length; s++) {
    var sh = allSheets[s];
    var shName = sh.getName();
    var shLow = shName.toLowerCase().trim();

    if (systemSheets[shLow]) continue;

    if (shLow === "adhoc_tasks") {
      var lastCol = Math.max(sh.getLastColumn(), 7);
      var row1 = sh.getRange(1, 1, 1, lastCol).getValues()[0];
      var hasVid = false;
      for (var c = 0; c < row1.length; c++) {
        var h = String(row1[c] || "").toLowerCase().trim();
        if (h.includes("video") || h.includes("youtube")) { hasVid = true; break; }
      }
      // Cleanly ensure missing headers for cols 6-9 without altering any data rows
      if (!String(row1[5] || "").trim()) sh.getRange(1, 6).setValue("Reference Photo");
      if (!String(row1[6] || "").trim()) sh.getRange(1, 7).setValue("Task Frequency");
      if (lastCol < 8 || !String(row1[7] || "").trim()) sh.getRange(1, 8).setValue("Step-by-Step SOP");
      if (lastCol < 10 || !String(row1[9] || "").trim()) sh.getRange(1, 10).setValue("Assigned By");
      if (!hasVid) {
        var targetCol = 9;
        var hCell = sh.getRange(1, targetCol);
        hCell.setValue("Training Video URL")
             .setBackground("#1f6feb")
             .setFontColor("#ffffff")
             .setFontWeight("bold")
             .setHorizontalAlignment("center");
        try { sh.setColumnWidth(targetCol, 240); } catch(e) {}
        results.push({ sheet: shName, action: "added Training Video URL at col " + targetCol });
      } else {
        results.push({ sheet: shName, action: "already has video column" });
      }
      continue;
    }

    var lastRow = sh.getLastRow();
    var lastCol = sh.getLastColumn();
    if (lastCol === 0) continue;

    var checkRows = Math.min(lastRow || 1, 2);
    var headerGrid = sh.getRange(1, 1, checkRows, lastCol).getValues();
    var isTaskSheet = !!staffOrRoleSet[shLow];
    if (!isTaskSheet) {
      for (var hr = 0; hr < headerGrid.length; hr++) {
        if (headerGrid[hr].some(function(v) {
          var sVal = String(v || "").toLowerCase().trim();
          return sVal.includes("frequency") || sVal.includes("task name") || sVal.includes("subtask") || sVal.includes("daily");
        })) {
          isTaskSheet = true;
          break;
        }
      }
    }

    if (!isTaskSheet) continue;

    var alreadyHasVid = false;
    for (var hr = 0; hr < headerGrid.length; hr++) {
      for (var hc = 0; hc < headerGrid[hr].length; hc++) {
        var cellLow = String(headerGrid[hr][hc] || "").toLowerCase().trim();
        if (cellLow.includes("video") || cellLow.includes("youtube") || cellLow.includes("tutorial") || cellLow === "yt") {
          alreadyHasVid = true;
          break;
        }
      }
      if (alreadyHasVid) break;
    }

    if (!alreadyHasVid) {
      var newCol = lastCol + 1;
      var cell = sh.getRange(1, newCol);
      cell.setValue("Training Video URL")
          .setBackground("#1f6feb")
          .setFontColor("#ffffff")
          .setFontWeight("bold")
          .setHorizontalAlignment("center");
      try { sh.setColumnWidth(newCol, 240); } catch(e) {}
      results.push({ sheet: shName, action: "added Training Video URL at col " + newCol });
    } else {
      results.push({ sheet: shName, action: "already has video column" });
    }
  }

  return { success: true, sheetsProcessed: results };
}


// =====================================================================
// 📌 CEO EXECUTIVE OPERATIONS RADAR (LIVE PULSE & COMPLIANCE COMMAND)
// =====================================================================
function getCeoOperationsRadar() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var masterSheet = ss.getSheetByName("staff master");
  if (!masterSheet) {
    return {
      pulse: { totalStaff: 0, totalTasksDue: 0, totalCompleted: 0, totalOverdue: 0, totalPending: 0, executionRate: 0 },
      staffList: []
    };
  }

  var mData = masterSheet.getDataRange().getValues();
  var activeStaff = [];

  for (var i = 1; i < mData.length; i++) {
    var name = mData[i][1] ? mData[i][1].toString().trim() : "";
    var role = mData[i][5] ? mData[i][5].toString().trim() : (mData[i][4] ? mData[i][4].toString().trim() : "Staff");
    var phone = mData[i][2] ? mData[i][2].toString().trim() : "";
    var rLower = role.toLowerCase();
    if (name && rLower !== "owner" && rLower !== "ceo" && rLower !== "admin" && !isExcludedSalesRole(role)) {
      activeStaff.push({ name: name, role: role, phone: phone });
    }
  }

  var totalTasksDue = 0;
  var totalCompleted = 0;
  var totalOverdue = 0;
  var totalPending = 0;
  var staffResults = [];

  var now = new Date();
  var nowMinutes = now.getHours() * 60 + now.getMinutes();
  var radarRulesMap = {};
  var radarAbsentsMap = {};
  try {
    radarRulesMap = getShadowRulesMap(ss).map;
    radarAbsentsMap = getTodayAbsenceState(ss).activeAbsents;
  } catch(e) {}

  for (var s = 0; s < activeStaff.length; s++) {
    var member = activeStaff[s];
    var tasks = [];
    try {
      tasks = getTasksForRole(member.role, member.name);
    } catch(e) {
      tasks = [];
    }

    var dailyTasks = [];
    var sCompleted = 0;
    var sOverdue = 0;
    var sPending = 0;

    for (var t = 0; t < tasks.length; t++) {
      var item = tasks[t];
      if (item.type && item.type !== "Daily" && item.type !== "Weekly" && item.type !== "Monthly") continue;

      var isDone = item.status && (item.status.indexOf("Uploaded") !== -1 || item.status.indexOf("Completed") !== -1 || item.status.indexOf("Skipped") !== -1);
      var isOverdue = false;
      var overdueText = "";

      if (!isDone) {
        var match = (item.deadline || "").match(/(\d{1,2}):(\d{2})\s*(AM|PM)/i);
        if (match) {
          var h = parseInt(match[1], 10);
          var m = parseInt(match[2], 10);
          var ampm = match[3].toUpperCase();
          if (ampm === "PM" && h < 12) h += 12;
          if (ampm === "AM" && h === 12) h = 0;
          var deadMins = h * 60 + m;
          if (nowMinutes > deadMins) {
            isOverdue = true;
            var diff = nowMinutes - deadMins;
            var hrs = Math.floor(diff / 60);
            var mins = diff % 60;
            overdueText = (hrs > 0 ? hrs + "h " : "") + mins + "m late";
          }
        }
      }

      if (isDone) {
        sCompleted++;
      } else {
        sPending++;
        if (isOverdue) sOverdue++;
      }

      dailyTasks.push({
        task: item.task,
        subTask: item.subTask,
        deadline: item.deadline,
        timeSlot: item.timeSlot,
        points: item.points,
        status: item.status,
        isDone: isDone,
        isOverdue: isOverdue,
        overdueText: overdueText,
        proofUrl: item.proofUrl || "",
        submitTime: item.submitTime || "",
        sourceSheet: item.sourceSheet
      });
    }

    dailyTasks = sortTasksChronologicallyBackend(dailyTasks);
    totalTasksDue += dailyTasks.length;
    totalCompleted += sCompleted;
    totalOverdue += sOverdue;
    totalPending += sPending;

    var memKey = normalizeShadowKey(member.name);
    var isAbsentMem = Boolean(radarAbsentsMap[memKey]);
    var coveredByMem = isAbsentMem ? resolveActiveShadow(member.name, radarRulesMap, radarAbsentsMap) : "";
    var coveringList = getPrimaryStaffCoveredTodayBy(member.name, ss);
    if (isAbsentMem && sOverdue > 0) {
      totalOverdue = Math.max(0, totalOverdue - sOverdue);
      sOverdue = 0;
    }
    var sRate = dailyTasks.length > 0 ? Math.round((sCompleted / dailyTasks.length) * 100) : 100;

    staffResults.push({
      isAbsentToday: isAbsentMem,
      coveredByShadow: coveredByMem,
      shadowingFor: coveringList,
      name: member.name,
      role: member.role,
      phone: member.phone,
      total: dailyTasks.length,
      completed: sCompleted,
      overdue: sOverdue,
      pending: sPending,
      rate: sRate,
      tasks: dailyTasks
    });
  }

  var overallRate = totalTasksDue > 0 ? Math.round((totalCompleted / totalTasksDue) * 100) : 100;

  // 📦 INJECT LIVE ORDER PROCESSING RADAR
  var orderData = getOrdersForRole("CEO", "");
  var allOrders = orderData.orders || [];
  var activeOrders = allOrders.filter(function(o){ return !o.isFullyCompleted; });
  var completedOrders = allOrders.filter(function(o){ return o.isFullyCompleted; });
  var overdueOrders = activeOrders.filter(function(o){ return o.isOverdue; });

  var stageBreakdown = {
    balanceCheck: activeOrders.filter(function(o){ return o.currentStageNum === 1; }).length,
    confirmation: activeOrders.filter(function(o){ return o.currentStageNum === 2; }).length,
    stockPicking: activeOrders.filter(function(o){ return o.currentStageNum === 3; }).length,
    invoicing: activeOrders.filter(function(o){ return o.currentStageNum === 4; }).length,
    packingDispatch: activeOrders.filter(function(o){ return o.currentStageNum === 5; }).length,
    logistics: activeOrders.filter(function(o){ return o.currentStageNum === 6; }).length,
    deliveryComms: activeOrders.filter(function(o){ return o.currentStageNum === 7; }).length,
    delivered: activeOrders.filter(function(o){ return o.currentStageNum === 8; }).length,
    finalRating: activeOrders.filter(function(o){ return o.currentStageNum === 9; }).length
  };

  return {
    pulse: {
      totalStaff: activeStaff.length,
      totalTasksDue: totalTasksDue,
      totalCompleted: totalCompleted,
      totalOverdue: totalOverdue,
      totalPending: totalPending,
      executionRate: overallRate
    },
    staffList: staffResults,
    orderPipeline: {
      totalActive: activeOrders.length,
      totalCompletedToday: completedOrders.length,
      totalOverdue: overdueOrders.length,
      cutoff: orderData.cutoff,
      stageBreakdown: stageBreakdown,
      activeOrders: activeOrders.slice(0, 30)
    },
    absentCount: Object.keys(radarAbsentsMap).length,
    recentCompletions: getCeoCompletedTasksFeed(250),
    ceoContact: getCeoContactInfo()
  };
}

// =====================================================================
// 📌 SAVE SHIFT HANDOVER REPORT (AUTO-CALCULATED DAY-END AUDIT LOG)
// =====================================================================
function saveShiftHandover(staffName, role, completedCount, totalCount, pendingTasks, notes) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Shift_Handovers");
  if (!sheet) {
    sheet = ss.insertSheet("Shift_Handovers");
    var headers = ["Timestamp", "Staff Name", "Role", "Completed Tasks", "Total Tasks", "Completion %", "Pending / Carried Forward", "Handover Notes"];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length).setBackground("#1f6feb").setFontColor("#ffffff").setFontWeight("bold");
    sheet.setFrozenRows(1);
  }

  var tz = Session.getScriptTimeZone();
  var now = new Date();
  var timeStr = Utilities.formatDate(now, tz, "yyyy-MM-dd HH:mm:ss");
  var rate = totalCount > 0 ? Math.round((completedCount / totalCount) * 100) + "%" : "100%";

  sheet.appendRow([
    timeStr,
    staffName || "",
    role || "",
    completedCount || 0,
    totalCount || 0,
    rate,
    pendingTasks || "None",
    notes || ""
  ]);

  return { success: true, timestamp: timeStr };
}


// =====================================================================
// 📊 POINTS LEDGER & AUDIT BREAKDOWN (ITEMIZED TASK POINTS WITH ON-TIME BONUS)
// =====================================================================
function getStaffPointsLedger(staffName, period) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var subSheet = ss.getSheetByName("Task_Submissions");
  var role = getStaffRoleByName(staffName);
  var periodClean = (period || 'daily').toLowerCase();
  if (periodClean === 'today') periodClean = 'daily';

  var tz = Session.getScriptTimeZone();
  var now = new Date();
  var todayStr = Utilities.formatDate(now, tz, "yyyy-MM-dd");

  var dayOfWeek = now.getDay();
  var diffToMon = (dayOfWeek === 0 ? -6 : 1) - dayOfWeek;
  var startOfWeek = new Date(now.getFullYear(), now.getMonth(), now.getDate() + diffToMon, 0, 0, 0, 0);
  var startOfLastWeek = new Date(startOfWeek.getTime() - (7 * 24 * 60 * 60 * 1000));

  var currYear = now.getFullYear();
  var currMonth = now.getMonth();
  var lastMonthYear = currMonth === 0 ? currYear - 1 : currYear;
  var lastMonth = currMonth === 0 ? 11 : currMonth - 1;

  var currQuarter = Math.floor(currMonth / 3);
  var lastQuarter = currQuarter === 0 ? 3 : currQuarter - 1;
  var lastQuarterYear = currQuarter === 0 ? currYear - 1 : currYear;

  var targetClean = staffName ? staffName.toString().trim().toUpperCase() : "";

  // 1. Get Routine tasks for this staff
  var allRoutineTasks = [];
  try {
    allRoutineTasks = getTasksForRole(role, staffName);
  } catch(e) {}

  var dailyRoutine = allRoutineTasks.filter(function(t) { return t.type === 'Daily'; });
  var weeklyRoutine = allRoutineTasks.filter(function(t) { return t.type === 'Weekly'; });
  var monthlyRoutine = allRoutineTasks.filter(function(t) { return t.type === 'Monthly'; });

  // 2. Scan submissions
  var entries = [];
  var totalEarned = 0;
  var completedCount = 0;
  var onTimeCount = 0;
  var submittedTitlesMap = {};

  if (subSheet && subSheet.getLastRow() > 1) {
    var subRange = subSheet.getDataRange();
    var subData = subRange.getValues();
    var subFormulas = [];
    try { subFormulas = subRange.getFormulas(); } catch(e) {}

    for (var j = subData.length - 1; j >= 1; j--) {
      var rStaff = subData[j][1] ? subData[j][1].toString().trim().toUpperCase() : "";
      if (targetClean !== "" && rStaff !== targetClean && !rStaff.includes(targetClean) && !targetClean.includes(rStaff)) continue;

      var rawDate = subData[j][0];
      var subDate = (rawDate instanceof Date) ? rawDate : new Date(rawDate);
      if (isNaN(subDate.getTime())) continue;

      var subYear = subDate.getFullYear();
      var subMonth = subDate.getMonth();
      var subDateStr = Utilities.formatDate(subDate, tz, "yyyy-MM-dd");
      var subQuarter = Math.floor(subMonth / 3);

      var isMatchPeriod = false;
      if (periodClean === 'daily' && subDateStr === todayStr) isMatchPeriod = true;
      else if (periodClean === 'weekly' && subDate >= startOfWeek) isMatchPeriod = true;
      else if (periodClean === 'lastweek' && subDate >= startOfLastWeek && subDate < startOfWeek) isMatchPeriod = true;
      else if (periodClean === 'monthly' && subYear === currYear && subMonth === currMonth) isMatchPeriod = true;
      else if (periodClean === 'lastmonth' && subYear === lastMonthYear && subMonth === lastMonth) isMatchPeriod = true;
      else if (periodClean === 'currentquarter' && subYear === currYear && subQuarter === currQuarter) isMatchPeriod = true;
      else if (periodClean === 'lastquarter' && subYear === lastQuarterYear && subQuarter === lastQuarter) isMatchPeriod = true;
      else if (periodClean === 'yearly' && subYear === currYear) isMatchPeriod = true;
      else if (periodClean === 'all') isMatchPeriod = true;

      if (!isMatchPeriod) continue;

      var pts = parseFloat(subData[j][10]) || 0;
      var tName = subData[j][4] ? subData[j][4].toString().trim() : "";
      var subTName = subData[j][5] ? subData[j][5].toString().trim() : "";
      var isDuplicateSub = subTName && (subTName.trim().toLowerCase() === tName.trim().toLowerCase() || subTName.trim().toLowerCase() === 'action required');
      var fullTitle = isDuplicateSub ? tName : (tName + (subTName ? " - " + subTName : ""));
      var deadline = subData[j][6] ? formatTimeFriendly(subData[j][6]) : "N/A";
      var submitTime = subData[j][7] ? formatTimeFriendly(subData[j][7]) : Utilities.formatDate(subDate, tz, "hh:mm a");
      var status = subData[j][8] ? subData[j][8].toString().trim() : "";
      var rawProofVal = subData[j][9] ? subData[j][9].toString().trim() : "";
      var rawProofFormula = (subFormulas[j] && subFormulas[j][9]) ? subFormulas[j][9].toString().trim() : "";
      var proofLink = extractSubmissionPhotoUrl(rawProofFormula, rawProofVal) || (rawProofVal.indexOf("http") === 0 ? rawProofVal : "");

      var compPts = pts >= 5 ? 5 : 0;
      var onTimePts = pts === 10 ? 5 : 0;
      var isOnTime = (pts === 10);

      totalEarned += pts;
      if (compPts > 0) completedCount++;
      if (onTimePts > 0) onTimeCount++;

      submittedTitlesMap[fullTitle.toLowerCase()] = true;
      submittedTitlesMap[tName.toLowerCase()] = true;

      entries.push({
        task: tName,
        subTask: subTName,
        fullTitle: fullTitle,
        deadline: deadline || "N/A",
        submitTime: submitTime,
        dateFormatted: Utilities.formatDate(subDate, tz, "dd MMM, hh:mm a"),
        completionPoints: compPts,
        onTimePoints: onTimePts,
        totalPoints: pts,
        isOnTime: isOnTime,
        status: status,
        proofLink: proofLink,
        isPending: false
      });
    }
  }

  // 3. If Daily, append any scheduled daily tasks that are still pending
  if (periodClean === 'daily') {
    for (var d = 0; d < dailyRoutine.length; d++) {
      var item = dailyRoutine[d];
      var isDup = item.subTask && (item.subTask.trim().toLowerCase() === item.task.trim().toLowerCase() || item.subTask.trim().toLowerCase() === 'action required');
      var itemFullTitle = isDup ? item.task : (item.task + (item.subTask ? " - " + item.subTask : ""));
      var checkKey1 = (item.task + (item.subTask ? " - " + item.subTask : "")).toLowerCase();
      var checkKey2 = item.task.toLowerCase();

      if (!submittedTitlesMap[checkKey1] && !submittedTitlesMap[checkKey2] && !submittedTitlesMap[itemFullTitle.toLowerCase()]) {
        var itemDeadline = item.deadline ? formatTimeFriendly(item.deadline) : "07:00 PM";
        entries.push({
          task: item.task,
          subTask: item.subTask,
          fullTitle: itemFullTitle,
          deadline: itemDeadline,
          submitTime: "Pending ⏳",
          dateFormatted: "Today",
          completionPoints: 0,
          onTimePoints: 0,
          totalPoints: 0,
          isOnTime: false,
          status: "Pending ⏳",
          proofLink: "",
          isPending: true
        });
      }
    }
  }

  // 4. Calculate Max Possible Points & Percentage
  var expectedCount = 0;
  if (periodClean === 'daily') {
    expectedCount = Math.max(entries.length, dailyRoutine.length, 1);
  } else if (periodClean === 'weekly') {
    var dayOfWeekNum = (dayOfWeek === 0 ? 7 : dayOfWeek);
    expectedCount = Math.max(entries.length, (dailyRoutine.length * dayOfWeekNum) + weeklyRoutine.length, 1);
  } else if (periodClean === 'lastweek') {
    var lastWkExpected = (dailyRoutine.length * 7) + weeklyRoutine.length;
    expectedCount = Math.max(entries.length, lastWkExpected, 1);
  } else if (periodClean === 'monthly') {
    var dayOfMonth = now.getDate();
    expectedCount = Math.max(entries.length, (dailyRoutine.length * dayOfMonth) + (weeklyRoutine.length * Math.ceil(dayOfMonth / 7)) + monthlyRoutine.length, 1);
  } else if (periodClean === 'lastmonth') {
    var daysInLastMonth = new Date(lastMonthYear, lastMonth + 1, 0).getDate();
    var lastMoExpected = (dailyRoutine.length * daysInLastMonth) + (weeklyRoutine.length * Math.round(daysInLastMonth / 7)) + monthlyRoutine.length;
    expectedCount = Math.max(entries.length, lastMoExpected, 1);
  } else {
    expectedCount = Math.max(entries.length, 1);
  }

  var maxPossiblePoints = expectedCount * 10;
  var percentage = maxPossiblePoints > 0 ? Math.min(100, Math.round((totalEarned / maxPossiblePoints) * 100)) : 0;

  var labelMap = {
    daily: 'Daily (Today)',
    weekly: 'Weekly (This Week)',
    lastweek: 'Last Week',
    monthly: 'Monthly (This Month)',
    lastmonth: 'Last Month',
    all: 'All Time',
    currentquarter: 'Current Quarter',
    lastquarter: 'Last Quarter',
    yearly: 'Yearly'
  };

  return {
    success: true,
    staffName: staffName,
    role: role,
    period: periodClean,
    periodLabel: labelMap[periodClean] || 'Points Ledger',
    earnedPoints: totalEarned,
    maxPoints: maxPossiblePoints,
    percentage: percentage,
    totalTasks: expectedCount,
    completedCount: completedCount,
    onTimeCount: onTimeCount,
    entries: entries
  };
}


// =====================================================================
// 🏢 CEO COMPANY & STAFF OPERATIONS AUDIT REPORT ACROSS ALL 9 PERIODS
// =====================================================================
function getCompanyOperationsReport(period) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var masterSheet = ss.getSheetByName("staff master");
  var subSheet = ss.getSheetByName("Task_Submissions");
  var periodClean = (period || 'today').toLowerCase().trim();

  var tz = Session.getScriptTimeZone();
  var now = new Date();
  var currYear = now.getFullYear();
  var currMonth = now.getMonth();
  var currDate = now.getDate();
  var dayOfWeek = now.getDay();

  var start, end, periodLabel;
  if (periodClean === 'today' || periodClean === 'daily') {
    start = new Date(currYear, currMonth, currDate, 0, 0, 0, 0);
    end = new Date(currYear, currMonth, currDate, 23, 59, 59, 999);
    periodLabel = 'Aaj (Today)';
  } else if (periodClean === 'yesterday') {
    start = new Date(currYear, currMonth, currDate - 1, 0, 0, 0, 0);
    end = new Date(currYear, currMonth, currDate - 1, 23, 59, 59, 999);
    periodLabel = 'Kal (Yesterday)';
  } else if (periodClean === 'thisweek' || periodClean === 'weekly') {
    var diffToMon = (dayOfWeek === 0 ? -6 : 1) - dayOfWeek;
    start = new Date(currYear, currMonth, currDate + diffToMon, 0, 0, 0, 0);
    end = now;
    periodLabel = 'This Week';
  } else if (periodClean === 'lastweek') {
    var diffToMon2 = (dayOfWeek === 0 ? -6 : 1) - dayOfWeek;
    var monThisWeek = new Date(currYear, currMonth, currDate + diffToMon2, 0, 0, 0, 0);
    start = new Date(monThisWeek.getTime() - 7 * 24 * 60 * 60 * 1000);
    end = new Date(monThisWeek.getTime() - 1);
    periodLabel = 'Last Week';
  } else if (periodClean === 'thismonth' || periodClean === 'monthly') {
    start = new Date(currYear, currMonth, 1, 0, 0, 0, 0);
    end = now;
    periodLabel = 'This Month';
  } else if (periodClean === 'lastmonth') {
    var lastMonthYear = currMonth === 0 ? currYear - 1 : currYear;
    var lastMonth = currMonth === 0 ? 11 : currMonth - 1;
    start = new Date(lastMonthYear, lastMonth, 1, 0, 0, 0, 0);
    var daysInLastMonth = new Date(lastMonthYear, lastMonth + 1, 0).getDate();
    end = new Date(lastMonthYear, lastMonth, daysInLastMonth, 23, 59, 59, 999);
    periodLabel = 'Last Month';
  } else if (periodClean === 'thisquarter' || periodClean === 'currentquarter') {
    var q = Math.floor(currMonth / 3);
    start = new Date(currYear, q * 3, 1, 0, 0, 0, 0);
    end = now;
    periodLabel = 'This Quarter';
  } else if (periodClean === 'lastquarter') {
    var currQ = Math.floor(currMonth / 3);
    var lastQ = currQ === 0 ? 3 : currQ - 1;
    var lastQYear = currQ === 0 ? currYear - 1 : currYear;
    start = new Date(lastQYear, lastQ * 3, 1, 0, 0, 0, 0);
    var endMonth = lastQ * 3 + 2;
    var daysInEndMonth = new Date(lastQYear, endMonth + 1, 0).getDate();
    end = new Date(lastQYear, endMonth, daysInEndMonth, 23, 59, 59, 999);
    periodLabel = 'Last Quarter';
  } else if (periodClean === 'thisyear' || periodClean === 'yearly') {
    start = new Date(currYear, 0, 1, 0, 0, 0, 0);
    end = now;
    periodLabel = 'This Year';
  } else {
    start = new Date(currYear, currMonth, currDate, 0, 0, 0, 0);
    end = new Date(currYear, currMonth, currDate, 23, 59, 59, 999);
    periodLabel = 'Aaj (Today)';
  }

  // 1. Get all active staff from staff master
  var staffList = [];
  var staffMap = {};
  if (masterSheet) {
    var mData = masterSheet.getDataRange().getValues();
    for (var i = 1; i < mData.length; i++) {
      var sName = mData[i][1] ? mData[i][1].toString().trim() : "";
      var sRole = mData[i][5] ? mData[i][5].toString().trim() : (mData[i][4] ? mData[i][4].toString().trim() : "Staff");
      var sPhone = mData[i][2] ? mData[i][2].toString().trim() : "";
      if (sName && sRole.toLowerCase() !== "owner" && sRole.toLowerCase() !== "ceo" && sRole.toLowerCase() !== "admin" && !isExcludedSalesRole(sRole) && !staffMap[sName.toUpperCase()]) {
        var staffObj = {
          name: sName,
          role: sRole,
          phone: sPhone,
          assignedCount: 0,
          completedCount: 0,
          onTimeCount: 0,
          lateCount: 0,
          missedCount: 0,
          earnedPoints: 0,
          maxPoints: 0,
          scorePct: 0,
          tasks: []
        };
        staffMap[sName.toUpperCase()] = staffObj;
        staffList.push(staffObj);
      }
    }
  }

  // 2. Scan submissions
  var allSubmittedTasksMap = {};
  var taskSubmissionsList = [];

  if (subSheet && subSheet.getLastRow() > 1) {
    var subRange = subSheet.getDataRange();
    var subData = subRange.getValues();
    var subFormulas = [];
    try { subFormulas = subRange.getFormulas(); } catch(e) {}
    for (var j = subData.length - 1; j >= 1; j--) {
      var rStaff = subData[j][1] ? subData[j][1].toString().trim() : "";
      if (!rStaff) continue;
      var staffUpper = rStaff.toUpperCase();
      var targetStaffObj = staffMap[staffUpper];
      if (!targetStaffObj) {
        var matchKey = Object.keys(staffMap).find(function(k) { return k === staffUpper || k.includes(staffUpper) || staffUpper.includes(k); });
        if (matchKey) targetStaffObj = staffMap[matchKey];
      }
      if (!targetStaffObj) continue;

      var rawDate = subData[j][0];
      var subDate = (rawDate instanceof Date) ? rawDate : new Date(rawDate);
      if (isNaN(subDate.getTime())) continue;

      if (subDate.getTime() < start.getTime() || subDate.getTime() > end.getTime()) continue;

      var pts = parseFloat(subData[j][10]) || 0;
      var tName = subData[j][4] ? subData[j][4].toString().trim() : "";
      var subTName = subData[j][5] ? subData[j][5].toString().trim() : "";
      var isDuplicateSub = subTName && (subTName.trim().toLowerCase() === tName.trim().toLowerCase() || subTName.trim().toLowerCase() === 'action required');
      var fullTitle = isDuplicateSub ? tName : (tName + (subTName ? " - " + subTName : ""));
      var deadline = subData[j][6] ? formatTimeFriendly(subData[j][6]) : "N/A";
      var submitTime = subData[j][7] ? formatTimeFriendly(subData[j][7]) : Utilities.formatDate(subDate, tz, "hh:mm a");
      var status = subData[j][8] ? subData[j][8].toString().trim() : "Completed ✅";
      var rawProofVal = subData[j][9] ? subData[j][9].toString().trim() : "";
      var rawProofFormula = (subFormulas[j] && subFormulas[j][9]) ? subFormulas[j][9].toString().trim() : "";
      var proofUrlMatch = rawProofFormula.match(/=HYPERLINK\("([^"]+)"/i) || rawProofFormula.match(/(https?:\/\/[^\s",)]+)/i) || rawProofVal.match(/(https?:\/\/[^\s",)]+)/i);
      var proofLink = proofUrlMatch ? proofUrlMatch[1] : "";
      var proofLabel = rawProofVal || (proofLink ? "📷 View Photo" : "");
      var taskType = subData[j][3] ? subData[j][3].toString().trim() : "Daily";

      var isOnTime = (pts === 10);
      var timingStatus = isOnTime ? "On-Time" : (pts === 5 ? "Late" : "Skipped");

      targetStaffObj.completedCount++;
      targetStaffObj.earnedPoints += pts;
      if (isOnTime) targetStaffObj.onTimeCount++;
      else targetStaffObj.lateCount++;

      var dateKey = Utilities.formatDate(subDate, tz, "yyyy-MM-dd");
      allSubmittedTasksMap[targetStaffObj.name.toUpperCase() + "|" + fullTitle.toUpperCase() + "|" + dateKey] = true;
      allSubmittedTasksMap[targetStaffObj.name.toUpperCase() + "|" + tName.toUpperCase() + "|" + dateKey] = true;

      var taskItem = {
        staffName: targetStaffObj.name,
        role: targetStaffObj.role,
        task: tName,
        subTask: subTName,
        fullTitle: fullTitle,
        taskType: taskType,
        deadline: deadline,
        submitTime: submitTime,
        dateFormatted: Utilities.formatDate(subDate, tz, "dd MMM, hh:mm a"),
        status: status,
        timingStatus: timingStatus,
        points: pts,
        isOnTime: isOnTime,
        isCompleted: true,
        isMissed: false,
        proofLink: proofLink,
        proofLabel: proofLabel
      };

      targetStaffObj.tasks.push(taskItem);
      taskSubmissionsList.push(taskItem);
    }
  }

  // 3. Calculate Expected Tasks & Pending/Missed Tasks for each staff
  for (var s = 0; s < staffList.length; s++) {
    var st = staffList[s];
    var rTasks = [];
    try { rTasks = getTasksForRole(st.role, st.name) || []; } catch(e) {}
    
    var dailyRoutine = rTasks.filter(function(t) { return t.type === 'Daily'; });
    var weeklyRoutine = rTasks.filter(function(t) { return t.type === 'Weekly'; });
    var monthlyRoutine = rTasks.filter(function(t) { return t.type === 'Monthly'; });

    var compAbsMap = {};
    var compRulesMap = {};
    if (periodClean === 'today' || periodClean === 'daily') {
      try {
        compRulesMap = getShadowRulesMap(ss).map;
        compAbsMap = getTodayAbsenceState(ss).activeAbsents;
      } catch(e) {}
    }
    if (periodClean === 'today' || periodClean === 'daily') {
      var isStAbs = Boolean(compAbsMap[normalizeShadowKey(st.name)]);
      st.isAbsentToday = isStAbs;
      st.coveredByShadow = isStAbs ? resolveActiveShadow(st.name, compRulesMap, compAbsMap) : "";
      if (isStAbs) {
        st.assignedCount = st.completedCount;
        st.missedCount = 0;
      } else {
        st.assignedCount = Math.max(st.completedCount, dailyRoutine.length);
      }
      var todayDateKey = Utilities.formatDate(now, tz, "yyyy-MM-dd");
      if (!st.isAbsentToday) {
      for (var d = 0; d < dailyRoutine.length; d++) {
        var dt = dailyRoutine[d];
        var isDup = dt.subTask && (dt.subTask.trim().toLowerCase() === dt.task.trim().toLowerCase() || dt.subTask.trim().toLowerCase() === 'action required');
        var dTitle = isDup ? dt.task : (dt.task + (dt.subTask ? " - " + dt.subTask : ""));
        var mapKey1 = st.name.toUpperCase() + "|" + dTitle.toUpperCase() + "|" + todayDateKey;
        var mapKey2 = st.name.toUpperCase() + "|" + dt.task.toUpperCase() + "|" + todayDateKey;
        if (!allSubmittedTasksMap[mapKey1] && !allSubmittedTasksMap[mapKey2]) {
          st.missedCount++;
          var pendingItem = {
            staffName: st.name,
            role: st.role,
            task: dt.task,
            subTask: dt.subTask || "",
            fullTitle: dTitle,
            taskType: "Daily",
            deadline: dt.deadline ? formatTimeFriendly(dt.deadline) : "07:00 PM",
            submitTime: "--",
            dateFormatted: "Today",
            status: "Pending ⏳",
            timingStatus: "Missed",
            points: 0,
            isOnTime: false,
            isCompleted: false,
            isMissed: true,
            proofLink: ""
          };
          st.tasks.push(pendingItem);
          taskSubmissionsList.push(pendingItem);
        }
      }
      }
    } else if (periodClean === 'yesterday') {
      st.assignedCount = Math.max(st.completedCount, dailyRoutine.length);
      var yesterdayDate = new Date(now.getTime() - 24 * 60 * 60 * 1000);
      var yesterdayDateKey = Utilities.formatDate(yesterdayDate, tz, "yyyy-MM-dd");
      for (var d2 = 0; d2 < dailyRoutine.length; d2++) {
        var dt2 = dailyRoutine[d2];
        var isDup2 = dt2.subTask && (dt2.subTask.trim().toLowerCase() === dt2.task.trim().toLowerCase() || dt2.subTask.trim().toLowerCase() === 'action required');
        var dTitle2 = isDup2 ? dt2.task : (dt2.task + (dt2.subTask ? " - " + dt2.subTask : ""));
        var mKey1 = st.name.toUpperCase() + "|" + dTitle2.toUpperCase() + "|" + yesterdayDateKey;
        var mKey2 = st.name.toUpperCase() + "|" + dt2.task.toUpperCase() + "|" + yesterdayDateKey;
        if (!allSubmittedTasksMap[mKey1] && !allSubmittedTasksMap[mKey2]) {
          st.missedCount++;
          var missedItem = {
            staffName: st.name,
            role: st.role,
            task: dt2.task,
            subTask: dt2.subTask || "",
            fullTitle: dTitle2,
            taskType: "Daily",
            deadline: dt2.deadline ? formatTimeFriendly(dt2.deadline) : "07:00 PM",
            submitTime: "--",
            dateFormatted: "Kal (Yesterday)",
            status: "Nahi Hua ❌",
            timingStatus: "Missed",
            points: 0,
            isOnTime: false,
            isCompleted: false,
            isMissed: true,
            proofLink: ""
          };
          st.tasks.push(missedItem);
          taskSubmissionsList.push(missedItem);
        }
      }
    } else if (periodClean === 'thisweek' || periodClean === 'weekly') {
      var dayOfWeekNum = (dayOfWeek === 0 ? 7 : dayOfWeek);
      var expCount = (dailyRoutine.length * dayOfWeekNum) + weeklyRoutine.length;
      st.assignedCount = Math.max(st.completedCount, expCount, 1);
      st.missedCount = Math.max(0, st.assignedCount - st.completedCount);
    } else if (periodClean === 'lastweek') {
      var expLastWk = (dailyRoutine.length * 7) + weeklyRoutine.length;
      st.assignedCount = Math.max(st.completedCount, expLastWk, 1);
      st.missedCount = Math.max(0, st.assignedCount - st.completedCount);
    } else if (periodClean === 'thismonth' || periodClean === 'monthly') {
      var expMonth = (dailyRoutine.length * currDate) + (weeklyRoutine.length * Math.ceil(currDate / 7)) + monthlyRoutine.length;
      st.assignedCount = Math.max(st.completedCount, expMonth, 1);
      st.missedCount = Math.max(0, st.assignedCount - st.completedCount);
    } else if (periodClean === 'lastmonth') {
      var daysLastMo = new Date(lastMonthYear, lastMonth + 1, 0).getDate();
      var expLastMo = (dailyRoutine.length * daysLastMo) + (weeklyRoutine.length * Math.round(daysLastMo / 7)) + monthlyRoutine.length;
      st.assignedCount = Math.max(st.completedCount, expLastMo, 1);
      st.missedCount = Math.max(0, st.assignedCount - st.completedCount);
    } else {
      st.assignedCount = Math.max(st.completedCount, dailyRoutine.length * 30, 1);
      st.missedCount = Math.max(0, st.assignedCount - st.completedCount);
    }

    st.maxPoints = Math.max(st.assignedCount * 10, st.earnedPoints, 10);
    st.scorePct = st.maxPoints > 0 ? Math.min(100, Math.round((st.earnedPoints / st.maxPoints) * 100)) : 0;
  }

  // 4. Calculate Overall Company Aggregates
  var companyAssigned = 0;
  var companyCompleted = 0;
  var companyOnTime = 0;
  var companyLate = 0;
  var companyMissed = 0;
  var companyEarned = 0;
  var companyMax = 0;

  for (var k = 0; k < staffList.length; k++) {
    companyAssigned += staffList[k].assignedCount;
    companyCompleted += staffList[k].completedCount;
    companyOnTime += staffList[k].onTimeCount;
    companyLate += staffList[k].lateCount;
    companyMissed += staffList[k].missedCount;
    companyEarned += staffList[k].earnedPoints;
    companyMax += staffList[k].maxPoints;
  }

  var companyScorePct = companyMax > 0 ? Math.min(100, Math.round((companyEarned / companyMax) * 100)) : 0;
  var companyOnTimePct = companyCompleted > 0 ? Math.round((companyOnTime / companyCompleted) * 100) : 0;
  var companyCompletionPct = companyAssigned > 0 ? Math.min(100, Math.round((companyCompleted / companyAssigned) * 100)) : 0;

  // Sort staff by score descending
  staffList.sort(function(a, b) { return b.scorePct - a.scorePct || b.completedCount - a.completedCount; });

  return {
    success: true,
    period: periodClean,
    periodLabel: periodLabel,
    company: {
      scorePct: companyScorePct,
      earnedPoints: companyEarned,
      maxPoints: companyMax,
      totalAssigned: companyAssigned,
      totalCompleted: companyCompleted,
      onTimeCount: companyOnTime,
      lateCount: companyLate,
      missedCount: companyMissed,
      onTimePct: companyOnTimePct,
      completionPct: companyCompletionPct
    },
    staffList: staffList,
    allTasks: taskSubmissionsList
  };
}

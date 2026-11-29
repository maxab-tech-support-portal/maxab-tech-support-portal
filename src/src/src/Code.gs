/**
 * MaxAB Tech Support Operations Hub — Unified High-Speed Backend Engine V13.2
 * Features:
 * - Strict @maxab.io Corporate Domain Enforcement across Login, OTP & User Provisioning
 * - Strict Africa/Cairo Timezone across all timestamps, shifts & logs
 * - HND- Tasks generated strictly upon incoming engineer 'Start Shift' (with LockService duplicate guard)
 * - Auto-Deduplication of legacy duplicate REP- and HND- records + 1-Based Normalization
 * - 15-Min Delay Rule & Cumulative Overtime+Delay Calculation
 * - Shift Status (In Progress / Closed) in Complete Shifts History
 */

const PORTAL_TITLE_V83 = "Tech Support Team Portal";
const WEEKLY_REPORT_EMAIL_V9 = "fintech.technicalsupport@maxab.io";
const CAIRO_TZ = "Africa/Cairo";
const ALLOWED_CORP_DOMAIN = "@maxab.io";

function isMaxabEmail_(email) {
  var clean = (email || "").toString().trim().toLowerCase();
  if (!clean) return false;
  return clean.indexOf(ALLOWED_CORP_DOMAIN, clean.length - ALLOWED_CORP_DOMAIN.length) !== -1;
}

function doGet(e) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    ensureV83UpgradesAndBackfill_(ss);
    ensureV9Upgrades_(ss);
    normalizeLegacyTasksTo1Based_(ss);
  } catch (err) {
    Logger.log("V13.2 Init check: " + err);
  }
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle(PORTAL_TITLE_V83)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function fmtCairo_(dt, pattern) {
  if (!dt) return "-";
  var d = (dt instanceof Date) ? dt : new Date(dt);
  if (isNaN(d.getTime())) return dt.toString();
  return Utilities.formatDate(d, CAIRO_TZ, pattern || "MM/dd/yyyy hh:mm a");
}

function fmtShiftClockOnly_(val) {
  if (!val) return "-";
  if (val instanceof Date) {
    return Utilities.formatDate(val, CAIRO_TZ, "hh:mm a");
  }
  var str = val.toString().trim();
  if (str.indexOf("GMT") !== -1 || str.indexOf("1899") !== -1) {
    var parsed = new Date(str);
    if (!isNaN(parsed.getTime())) return Utilities.formatDate(parsed, CAIRO_TZ, "hh:mm a");
  }
  return str;
}

// =============================================================================
// 1. AUTO-NORMALIZER & DEDUPLICATOR (1-BASED FOR ALL SHEETS)
// =============================================================================
function reindexSheetColumnFrom1_(ss, sheetName, colIdx, prefix) {
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet || sheet.getLastRow() <= 1) return;
  var numRows = sheet.getLastRow() - 1;
  var vals = sheet.getRange(2, colIdx, numRows, 1).getValues();
  var changed = false;
  var seq = 0;
  for (var i = 0; i < vals.length; i++) {
    var cur = (vals[i][0] || "").toString().trim();
    if (!cur) continue;
    seq++;
    var suffix = cur.indexOf("-TMP") !== -1 ? ("-TMP" + cur.split("-TMP")[1]) : "";
    var expected = prefix + "-" + seq + suffix;
    if (cur !== expected) {
      vals[i][0] = expected;
      changed = true;
    }
  }
  if (changed) sheet.getRange(2, colIdx, numRows, 1).setValues(vals);
}

function deduplicateHandoverReports_(ss) {
  var hoSheet = ss.getSheetByName("Shift_Handover_Reports");
  if (!hoSheet || hoSheet.getLastRow() <= 1) return {};
  var cols = Math.max(hoSheet.getLastColumn(), 27);
  var data = hoSheet.getRange(2, 1, hoSheet.getLastRow() - 1, cols).getValues();
  var seenKeys = {};
  var cleanRows = [];
  var repIdRemap = {};
  var seq = 0;

  for (var i = 0; i < data.length; i++) {
    var oldId = (data[i][0] || "").toString().trim();
    if (!oldId) continue;
    var minKey = fmtCairo_(data[i][1], "yyyy-MM-dd HH:mm");
    var dedupKey = (minKey + "|" + data[i][2] + "|" + data[i][4] + "|" + data[i][5] + "|" + data[i][7] + "|" + data[i][18]).toLowerCase();
    if (seenKeys[dedupKey]) {
      repIdRemap[oldId] = seenKeys[dedupKey];
      continue;
    }
    seq++;
    var newId = "REP-" + seq;
    seenKeys[dedupKey] = newId;
    repIdRemap[oldId] = newId;
    data[i][0] = newId;
    cleanRows.push(data[i]);
  }

  hoSheet.getRange(2, 1, hoSheet.getLastRow() - 1, cols).clearContent();
  if (cleanRows.length > 0) {
    hoSheet.getRange(2, 1, cleanRows.length, cols).setValues(cleanRows);
  }
  return repIdRemap;
}

function normalizeLegacyTasksTo1Based_(ss) {
  var props = PropertiesService.getScriptProperties();
  if (props.getProperty("TASKS_1BASED_MIGRATED_V131") === "true") return;

  reindexSheetColumnFrom1_(ss, "Overtimes_Log", 1, "OT");
  var repRemap = deduplicateHandoverReports_(ss);
  reindexSheetColumnFrom1_(ss, "Emergency_Exits_Log", 1, "EMG");
  reindexSheetColumnFrom1_(ss, "Delayed_Ready_Log", 1, "DLY");

  var tasksSheet = ss.getSheetByName("Tasks_Board");
  if (tasksSheet && tasksSheet.getLastRow() > 1) {
    var cols = Math.max(tasksSheet.getLastColumn(), 25);
    if (tasksSheet.getLastColumn() < 25) tasksSheet.getRange(1, 25).setValue("Created_By_Name");
    var data = tasksSheet.getRange(2, 1, tasksSheet.getLastRow() - 1, cols).getValues();
    var counters = { TSK: 0, HND: 0, TM: 0, PRJ: 0 };
    var parentByTitle = {};
    var parentCount = 0;
    var childCounters = {};
    var seenHndKeys = {};
    var cleanRows = [];

    for (var i = 0; i < data.length; i++) {
      var oldId = (data[i][0] || "").toString().trim();
      if (!oldId) continue;
      var wType = (data[i][13] || "").toString().trim();
      var stStr = (data[i][11] || "").toString().trim();
      var titleStr = (data[i][3] || "Routine").toString().trim();
      var refStr = (data[i][2] || "").toString().trim();
      if (repRemap[refStr]) {
        refStr = repRemap[refStr];
        data[i][2] = refStr;
        data[i][22] = refStr;
      }
      var prefix = oldId.split("-")[0];

      if (prefix === "COV") {
        prefix = (refStr.indexOf("REP-") === 0 || (data[i][10] || "").toString().indexOf("Handover") !== -1) ? "HND" : "TSK";
        data[i][13] = prefix;
      }

      if (prefix === "HND") {
        var minCreated = fmtCairo_(data[i][1], "yyyy-MM-dd HH:mm");
        var dedupKey = (minCreated + "|" + refStr + "|" + titleStr).toLowerCase();
        if (seenHndKeys[dedupKey]) {
          continue;
        }
        seenHndKeys[dedupKey] = true;
        data[i][24] = "System";
      }

      if (prefix === "RTN") {
        if (wType === "RTN-Parent" || stStr === "Prepared" || stStr.indexOf("Stopped") === 0) {
          parentCount++;
          var newPid = "RTN-" + parentCount;
          parentByTitle[titleStr.toLowerCase()] = newPid;
          data[i][0] = newPid;
          data[i][13] = "RTN-Parent";
        } else {
          var key = titleStr.toLowerCase();
          var pRef = parentByTitle[key];
          if (!pRef) {
            parentCount++;
            pRef = "RTN-" + parentCount;
            parentByTitle[key] = pRef;
          }
          childCounters[pRef] = (childCounters[pRef] || 0) + 1;
          data[i][0] = pRef + "." + childCounters[pRef];
          data[i][13] = "RTN";
          data[i][22] = pRef;
        }
      } else if (counters.hasOwnProperty(prefix)) {
        counters[prefix]++;
        data[i][0] = prefix + "-" + counters[prefix];
      }
      cleanRows.push(data[i]);
    }

    tasksSheet.getRange(2, 1, tasksSheet.getLastRow() - 1, cols).clearContent();
    if (cleanRows.length > 0) {
      tasksSheet.getRange(2, 1, cleanRows.length, cols).setValues(cleanRows);
    }
  }

  reindexSheetColumnFrom1_(ss, "Personal_Alerts", 1, "ALR");
  props.setProperty("TASKS_1BASED_MIGRATED_V131", "true");
}

function getNextChildRtnId_(tasksSheet, parentId) {
  var maxChild = 0;
  if (tasksSheet && tasksSheet.getLastRow() > 1) {
    var data = tasksSheet.getRange(2, 1, tasksSheet.getLastRow() - 1, Math.max(tasksSheet.getLastColumn(), 23)).getValues();
    for (var i = 0; i < data.length; i++) {
      var idVal = (data[i][0] || "").toString().trim();
      var pVal = (data[i][22] || "").toString().trim();
      if (pVal === parentId || idVal.indexOf(parentId + ".") === 0 || idVal.indexOf(parentId + " #") === 0) {
        var sep = idVal.indexOf(".") !== -1 ? "." : "#";
        var parts = idVal.split(sep);
        if (parts.length > 1) {
          var n = parseInt(parts[1], 10);
          if (!isNaN(n) && n > maxChild) maxChild = n;
        }
      }
    }
  }
  return parentId + "." + (maxChild + 1);
}

function appendAssigneeArrowTrail_(currentAssigned, nextAssignee, currentStatus) {
  var st = (currentStatus || "").toString().trim();
  if (st === "Resolved" || st === "Closed" || st === "Closed (Issued)") {
    return currentAssigned;
  }
  var cur = (currentAssigned || "").toString().trim();
  var nxt = (nextAssignee || "").toString().trim();
  if (!cur || cur === "-") return nxt;
  var segments = cur.split(" ➔ ");
  if (segments[segments.length - 1].toLowerCase() === nxt.toLowerCase()) return cur;
  return cur + " ➔ " + nxt;
}

function syncActiveShiftFromHistoryIfNeeded_(ss, props) {
  if (props.getProperty("ACTIVE_STATUS") === "ACTIVE" && props.getProperty("ACTIVE_AGENT")) return;
  var histSheet = ss.getSheetByName("Shifts_History");
  if (!histSheet || histSheet.getLastRow() <= 1) return;
  var data = histSheet.getRange(2, 1, histSheet.getLastRow() - 1, 8).getValues();
  for (var i = data.length - 1; i >= 0; i--) {
    var st = (data[i][6] || "").toString().trim();
    var act = (data[i][4] || "").toString().trim();
    if (st === "Closed" || act === "Check Out") break;
    if (st === "Active" && act.indexOf("Check In") !== -1) {
      var shfId = (data[i][1] || "SHF-1").toString().trim();
      var engRaw = (data[i][2] || "").toString().trim();
      var shfName = (data[i][3] || getAutoShift_()).toString().trim();
      var startDt = data[i][0] instanceof Date ? data[i][0] : new Date(data[i][0]);
      if (isNaN(startDt.getTime())) startDt = new Date();
      var endDt = calculateShiftEndTime_(startDt, shfName);

      var usersSheet = ss.getSheetByName("Users_Access");
      var resolvedEmail = engRaw;
      if (usersSheet && usersSheet.getLastRow() > 1) {
        var uData = usersSheet.getRange(2, 2, usersSheet.getLastRow() - 1, 2).getValues();
        for (var u = 0; u < uData.length; u++) {
          var nm = (uData[u][0] || "").toString().trim();
          var em = (uData[u][1] || "").toString().trim().toLowerCase();
          if (nm && engRaw.toLowerCase().indexOf(nm.toLowerCase()) !== -1) { resolvedEmail = em; break; }
          if (em && engRaw.toLowerCase().indexOf(em) !== -1) { resolvedEmail = em; break; }
        }
      }
      props.setProperties({
        "ACTIVE_STATUS": "ACTIVE",
        "ACTIVE_AGENT": resolvedEmail,
        "ACTIVE_SHIFT": shfName,
        "ACTIVE_SHIFT_ID": shfId,
        "ACTIVE_SHIFT_START_MS": startDt.getTime().toString(),
        "SHIFT_END_MS": endDt.getTime().toString()
      });
      break;
    }
  }
}

function hashPassword_(password) {
  var rawHash = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, password + "_MAXAB_SALT_2026");
  var txtHash = "";
  for (var i = 0; i < rawHash.length; i++) {
    var hashVal = rawHash[i];
    if (hashVal < 0) hashVal += 256;
    if (hashVal.toString(16).length == 1) txtHash += "0";
    txtHash += hashVal.toString(16);
  }
  return txtHash;
}

function validateStrongPassword_(pwd) {
  if (!pwd || pwd.length < 8) return "Password must be at least 8 characters long.";
  if (!/[A-Z]/.test(pwd)) return "Must include at least 1 UPPERCASE letter (A-Z).";
  if (!/[a-z]/.test(pwd)) return "Must include at least 1 lowercase letter (a-z).";
  if (!/[0-9]/.test(pwd)) return "Must include at least 1 number (0-9).";
  if (!/[^A-Za-z0-9]/.test(pwd)) return "Must include at least 1 special symbol (!@#$%^&*).";
  return "";
}

function getNextShiftName_(curShift) {
  if (curShift === "Morning") return "Night";
  if (curShift === "Night") return "Overnight";
  return "Morning";
}

function getAutoShift_() {
  var hr = parseInt(Utilities.formatDate(new Date(), CAIRO_TZ, "H"), 10);
  if (hr >= 10 && hr < 18) return "Morning";
  if (hr >= 18 || hr < 2) return "Night";
  return "Overnight";
}

function calculateShiftEndTime_(startTime, shiftType) {
  var end = new Date(startTime.getTime());
  var hrNow = parseInt(Utilities.formatDate(startTime, CAIRO_TZ, "H"), 10);
  if (shiftType === "Morning") {
    end.setHours(18, 0, 0, 0);
    if (end <= startTime) end.setDate(end.getDate() + 1);
  } else if (shiftType === "Night") {
    end.setHours(2, 0, 0, 0);
    if (hrNow >= 18) end.setDate(end.getDate() + 1);
  } else {
    end.setHours(10, 0, 0, 0);
    if (end <= startTime) end.setDate(end.getDate() + 1);
  }
  return end;
}

function getNextTaskIdByPrefix_(tasksSheet, prefix) {
  var maxNum = 0;
  if (tasksSheet && tasksSheet.getLastRow() > 1) {
    var data = tasksSheet.getRange(2, 1, tasksSheet.getLastRow() - 1, 14).getValues();
    for (var i = 0; i < data.length; i++) {
      var val = (data[i][0] || "").toString().trim();
      var wt = (data[i][13] || "").toString().trim();
      if (prefix === "RTN" && wt === "RTN-Parent") continue;
      if (val.indexOf(prefix + "-") === 0 && val.indexOf(".") === -1) {
        var num = parseInt(val.split("-")[1], 10);
        if (!isNaN(num) && num < 1000 && num > maxNum) maxNum = num;
      }
    }
  }
  return prefix + "-" + (maxNum + 1);
}

function getNextRtnParentId_(tasksSheet) {
  var maxNum = 0;
  if (tasksSheet && tasksSheet.getLastRow() > 1) {
    var data = tasksSheet.getRange(2, 1, tasksSheet.getLastRow() - 1, 14).getValues();
    for (var i = 0; i < data.length; i++) {
      var val = (data[i][0] || "").toString().trim();
      var wt = (data[i][13] || "").toString().trim();
      if (val.indexOf("RTN-") === 0 && val.indexOf(".") === -1 && (wt === "RTN-Parent" || (data[i][11] || "").toString() === "Prepared")) {
        var num = parseInt(val.split("-")[1], 10);
        if (!isNaN(num) && num < 1000 && num > maxNum) maxNum = num;
      }
    }
  }
  return "RTN-" + (maxNum + 1);
}

function getNextCodeStartingAt1_(sheet, colIndex, prefix) {
  var maxNum = 0;
  if (sheet && sheet.getLastRow() > 1) {
    var vals = sheet.getRange(2, colIndex, sheet.getLastRow() - 1, 1).getValues();
    for (var i = 0; i < vals.length; i++) {
      var val = (vals[i][0] || "").toString().trim();
      if (val.indexOf(prefix + "-") === 0) {
        var num = parseInt(val.split("-")[1], 10);
        if (!isNaN(num) && num < 1000 && num > maxNum) maxNum = num;
      }
    }
  }
  return prefix + "-" + (maxNum + 1);
}

function formatActorBadge_(userName, userEmail, delegateActorEmail) {
  if (delegateActorEmail && delegateActorEmail.toLowerCase() !== userEmail.toLowerCase()) {
    return userName + " [Via Act-As: " + delegateActorEmail + "]";
  }
  return userName;
}

function isUserSuperAdmin_(email) {
  email = (email || "").toString().trim().toLowerCase();
  if (!email) return false;
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var usersSheet = ss.getSheetByName("Users_Access");
  if (!usersSheet || usersSheet.getLastRow() <= 1) return false;
  var data = usersSheet.getRange(2, 1, usersSheet.getLastRow() - 1, Math.max(usersSheet.getLastColumn(), 9)).getValues();
  for (var i = 0; i < data.length; i++) {
    if ((data[i][2] || "").toString().trim().toLowerCase() === email && (data[i][5] || "").toString().trim() === "Super Admin") {
      return true;
    }
  }
  return false;
}

function getManagementEmails_(ss) {
  var list = [];
  var usersSheet = ss.getSheetByName("Users_Access");
  if (usersSheet && usersSheet.getLastRow() > 1) {
    var data = usersSheet.getRange(2, 1, usersSheet.getLastRow() - 1, 9).getValues();
    for (var i = 0; i < data.length; i++) {
      var em = (data[i][2] || "").toString().trim().toLowerCase();
      var role = (data[i][5] || "").toString().trim();
      var title = (data[i][4] || "").toString().trim().toLowerCase();
      if (em && (role === "Manager" || role === "Super Admin" || title.indexOf("manager") !== -1)) {
        list.push(em);
      }
    }
  }
  return list;
}

function safeWriteMasterLog_(source, action, outcome, details, refId, change, comment, adminNote, logTag, customCategory) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var logSheet = ss.getSheetByName("Master_System_Log");
    if (!logSheet) {
      logSheet = ss.insertSheet("Master_System_Log");
      logSheet.appendRow(["Timestamp", "Log ID", "Source", "Action", "Outcome", "Details", "Extra", "Shift", "Engineer", "Ref ID", "Change", "Comment", "Admin Note", "Log_Tag", "Log_Category"]);
    } else if (logSheet.getLastColumn() < 15) {
      logSheet.getRange(1, 14, 1, 2).setValues([["Log_Tag", "Log_Category"]]);
    }

    var cat = customCategory || "General";
    if (!customCategory) {
      if (source.indexOf("Shift") !== -1) cat = "Shift_Lifecycle";
      else if (source.indexOf("Handover") !== -1) cat = "Shift_Handover";
      else if (source.indexOf("Tasks") !== -1) cat = "Tasks_Board";
      else if (source.indexOf("Audit") !== -1 || source.indexOf("Manager") !== -1) cat = "Manager_Audit";
      else if (source.indexOf("Scheduler") !== -1) cat = "Smart_Scheduler";
      else if (source.indexOf("Knowledge") !== -1) cat = "Knowledge_Base";
      else if (source.indexOf("Auth") !== -1 || source.indexOf("ActAs") !== -1) cat = "Auth_ActAs";
      else if (source.indexOf("Emergency") !== -1) cat = "Emergency_Exit";
    }

    var props = PropertiesService.getScriptProperties();
    var shift = props.getProperty("ACTIVE_SHIFT") || "System";
    var agent = props.getProperty("ACTIVE_AGENT") || "System";
    var logId = "LOG-" + logSheet.getLastRow();
    logSheet.appendRow([
      new Date(), logId, source, action, outcome, details, "",
      shift, agent, refId || "-", change || "-", comment || "-", adminNote || "-", logTag || "Normal", cat
    ]);
    return logId;
  } catch (e) {
    Logger.log("Log error: " + e);
    return "";
  }
}

function webLogActAsEvent(mode, adminEmail, adminName, targetEmail, targetName) {
  try {
    var props = PropertiesService.getScriptProperties();
    var now = new Date();
    var nowStr = fmtCairo_(now, "MM/dd/yyyy hh:mm a");
    var timerKey = "ACT_AS_START_" + adminEmail.toLowerCase() + "_" + targetEmail.toLowerCase();

    if (mode === "START") {
      props.setProperty(timerKey, now.getTime().toString());
      safeWriteMasterLog_(
        "Auth_ActAs", "ACT_AS_START", "Active",
        adminName + " (" + adminEmail + ") entered Act-As Sandbox for [" + targetName + " (" + targetEmail + ")] at " + nowStr + " (Cairo)",
        targetEmail, "Admin -> " + targetEmail, "Strict Sandbox Mode Active", "-", "Normal", "Auth_ActAs"
      );
      pushNotificationAndEmail_(
        targetEmail,
        "👁️ Act-As Session Started on Your Profile",
        adminName + " (" + adminEmail + ") entered your profile in Act-As mode at " + nowStr + " (Cairo Time).",
        "tab-admin", false, "-", "Act_As"
      );
    } else {
      var startMs = parseInt(props.getProperty(timerKey) || "0", 10);
      var minsSpent = startMs > 0 ? Math.max(1, Math.round((now.getTime() - startMs) / 60000)) : 1;
      props.deleteProperty(timerKey);
      safeWriteMasterLog_(
        "Auth_ActAs", "ACT_AS_END", "Closed",
        adminName + " (" + adminEmail + ") exited Act-As Sandbox from [" + (targetName || targetEmail) + "] after " + minsSpent + " min(s)",
        targetEmail || "-", "Duration: " + minsSpent + "m", "Act-As Session Ended", "-", "Normal", "Auth_ActAs"
      );
      pushNotificationAndEmail_(
        targetEmail,
        "🔙 Act-As Session Ended (" + minsSpent + " min)",
        adminName + " (" + adminEmail + ") exited Act-As mode on your profile at " + nowStr + " (Cairo Time).\nTotal time spent: " + minsSpent + " minute(s).",
        "tab-admin", false, "-", "Act_As"
      );
    }
    return { success: true };
  } catch (e) {
    return { success: false, message: e.toString() };
  }
}

function webBulkTagMasterLogs(logIdsList, newTag, actorEmail) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var logSheet = ss.getSheetByName("Master_System_Log");
  if (!logSheet || logSheet.getLastRow() <= 1) return { success: false, message: "Logs empty." };
  if (logSheet.getLastColumn() < 14) logSheet.getRange(1, 14).setValue("Log_Tag");
  var tagVal = (newTag === "Test") ? "Test" : "Normal";
  var data = logSheet.getRange(2, 1, logSheet.getLastRow() - 1, 2).getValues();
  var cnt = 0;
  for (var i = 0; i < data.length; i++) {
    var lid = (data[i][1] || "").toString().trim();
    if (logIdsList.indexOf(lid) !== -1) {
      logSheet.getRange(i + 2, 14).setValue(tagVal);
      cnt++;
    }
  }
  return { success: true, message: "✅ Updated " + cnt + " log entries to [" + tagVal + "]!" };
}

function pushNotificationAndEmail_(targetEmails, title, message, linkTab, sendEmailFlag, refId, notifType) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var props = PropertiesService.getScriptProperties();
    var activeShift = props.getProperty("ACTIVE_SHIFT") || getAutoShift_();
    var notifSheet = ss.getSheetByName("Notifications_Center");
    if (!notifSheet) {
      notifSheet = ss.insertSheet("Notifications_Center");
      notifSheet.appendRow(["Notif ID", "Timestamp", "Target Email", "Title", "Message", "Link Tab", "Status", "Ref ID", "Read At", "Shift", "Notif Type"]);
    } else if (notifSheet.getLastColumn() < 11) {
      notifSheet.getRange(1, 8, 1, 4).setValues([["Ref ID", "Read At", "Shift", "Notif Type"]]);
    }
    var now = new Date();
    var emails = [];

    if (targetEmails === "ALL_TEAM" || (Array.isArray(targetEmails) && targetEmails.indexOf("ALL_TEAM") !== -1)) {
      var usersSheet = ss.getSheetByName("Users_Access");
      if (usersSheet && usersSheet.getLastRow() > 1) {
        var uData = usersSheet.getRange(2, 1, usersSheet.getLastRow() - 1, 9).getValues();
        for (var u = 0; u < uData.length; u++) {
          var em = (uData[u][2] || "").toString().trim().toLowerCase();
          var st = (uData[u][8] || "").toString().trim();
          if (em && em.indexOf("@") !== -1 && st !== "Suspended") emails.push(em);
        }
      }
    } else if (targetEmails === "MANAGEMENT") {
      emails = getManagementEmails_(ss);
    } else {
      emails = Array.isArray(targetEmails) ? targetEmails : [targetEmails];
    }

    var nType = notifType || "General";
    if (!notifType) {
      if (title.indexOf("Ticket") !== -1 || title.indexOf("mentioned") !== -1) nType = "Ticket_Update";
      else if (title.indexOf("Handover") !== -1 || title.indexOf("Brief") !== -1) nType = "Handover_Brief";
      else if (title.indexOf("Ready") !== -1 || title.indexOf("Shift") !== -1 || title.indexOf("Coverage") !== -1) nType = "Shift_Coverage";
      else if (title.indexOf("Schedule") !== -1 || title.indexOf("Leave") !== -1) nType = "Schedule_Leave";
      else if (title.indexOf("Knowledge") !== -1 || title.indexOf("Brand") !== -1 || title.indexOf("Provider") !== -1) nType = "Knowledge_Directory";
      else if (title.indexOf("Concern") !== -1 || title.indexOf("Overtime") !== -1) nType = "Management_Audit";
    }

    var seen = {};
    var rowsToAppend = [];
    var nextSeq = notifSheet.getLastRow();

    emails.forEach(function(em) {
      em = (em || "").toString().trim().toLowerCase();
      if (!em || em.indexOf("@") === -1 || seen[em]) return;
      seen[em] = true;

      var nId = "NTF-" + (10000 + nextSeq++);
      rowsToAppend.push([nId, now, em, title, message, linkTab || "tab-shifts", "Unread", refId || "-", "-", activeShift, nType]);

      if (sendEmailFlag) {
        try {
          MailApp.sendEmail({
            to: em,
            subject: "🔔 Tech Support Team Portal | " + title,
            htmlBody:
              "<div style='font-family:Arial,sans-serif;max-width:540px;margin:auto;border:1px solid #D0DCE8;border-radius:8px;overflow:hidden;'>" +
                "<div style='background:#005CB9;color:#fff;padding:15px 20px;font-weight:bold;font-size:16px;'>Tech Support Team Portal — MaxAB</div>" +
                "<div style='background:#E84C54;height:4px;'></div>" +
                "<div style='padding:20px;color:#0A2540;'>" +
                  "<h3 style='margin-top:0;color:#005CB9;'>" + title + "</h3>" +
                  "<p style='line-height:1.6;white-space:pre-line;'>" + message + "</p>" +
                "</div>" +
              "</div>"
          });
        } catch (mailErr) { Logger.log("Mail skip: " + mailErr); }
      }
    });

    if (rowsToAppend.length > 0) {
      notifSheet.getRange(notifSheet.getLastRow() + 1, 1, rowsToAppend.length, 11).setValues(rowsToAppend);
    }
  } catch (e) { Logger.log("Notif Error: " + e); }
}

function ensureV83UpgradesAndBackfill_(ss) {
  var kbSheet = ss.getSheetByName("Knowledge_Guidelines");
  if (!kbSheet) {
    kbSheet = ss.insertSheet("Knowledge_Guidelines");
    kbSheet.appendRow(["Article ID", "Category", "Title", "Content", "Updated At", "Updated By", "History JSON", "Review Status", "Reviewed By", "Item Type", "Country", "Sub Category", "Template Text", "Stop Reason"]);
  } else if (kbSheet.getLastColumn() < 14) {
    kbSheet.getRange(1, 8, 1, 7).setValues([["Review Status", "Reviewed By", "Item Type", "Country", "Sub Category", "Template Text", "Stop Reason"]]);
  }

  var mtgSheet = ss.getSheetByName("Team_Meetings");
  if (!mtgSheet) {
    mtgSheet = ss.insertSheet("Team_Meetings");
    mtgSheet.appendRow(["Meeting ID", "Meeting Type", "Title", "Meeting Date", "Meeting Time", "Facilitator", "Agenda", "Status", "Feedback JSON", "Final Agreed Updates", "Created At"]);
  }

  var hoSheet = ss.getSheetByName("Shift_Handover_Reports");
  if (hoSheet && hoSheet.getLastColumn() < 27) {
    hoSheet.getRange(1, 25, 1, 3).setValues([["Mismatch Verdict", "Mismatch Reviewed By", "Mismatch Screenshot"]]);
  }
}

function ensureV9Upgrades_(ss) {
  var conSheet = ss.getSheetByName("Audit_Concerns_Log");
  if (!conSheet) {
    conSheet = ss.insertSheet("Audit_Concerns_Log");
    conSheet.appendRow([
      "Concern ID", "Meeting Code", "Engineer Email", "Engineer Name", "Ref ID", "Ref Type",
      "Manager Comment", "Meeting Date", "Meeting Time", "Meet Link", "Calendar Event ID",
      "Engineer Ack Status", "Post Meeting Verdict", "Manager Feedback", "Created By", "Created At"
    ]);
  }

  var wkSheet = ss.getSheetByName("Weekly_Reports_Archive");
  if (!wkSheet) {
    wkSheet = ss.insertSheet("Weekly_Reports_Archive");
    wkSheet.appendRow(["Report Code", "Year", "Week Num", "Period Label", "Summary Text", "Metrics JSON", "Sent To", "Sent At", "Sent By"]);
  }

  var usersSheet = ss.getSheetByName("Users_Access");
  if (usersSheet && usersSheet.getLastColumn() < 13) {
    usersSheet.getRange(1, 13).setValue("Team_Name");
  }

  var tasksSheet = ss.getSheetByName("Tasks_Board");
  if (tasksSheet && tasksSheet.getLastColumn() < 25) {
    tasksSheet.getRange(1, 23, 1, 3).setValues([["Parent_Task_ID", "Tickets_Count", "Created_By_Name"]]);
  }

  var pAlSheet = ss.getSheetByName("Personal_Alerts");
  if (!pAlSheet) {
    pAlSheet = ss.insertSheet("Personal_Alerts");
    pAlSheet.appendRow(["Alert ID", "Created At", "Owner Email", "Title", "Country", "Details", "Trigger At", "Status", "Alert_Source", "Ring_History_JSON"]);
  } else if (pAlSheet.getLastColumn() < 10) {
    pAlSheet.getRange(1, 9, 1, 2).setValues([["Alert_Source", "Ring_History_JSON"]]);
  }

  var otSheet = ss.getSheetByName("Overtimes_Log");
  if (otSheet && otSheet.getLastColumn() < 15) {
    otSheet.getRange(1, 14, 1, 2).setValues([["Audit_Verdict", "Audited_By"]]);
  }

  var notifSheet = ss.getSheetByName("Notifications_Center");
  if (notifSheet && notifSheet.getLastColumn() < 11) {
    notifSheet.getRange(1, 8, 1, 4).setValues([["Ref ID", "Read At", "Shift", "Notif Type"]]);
  }
}

function ensureReferenceDataSeeded_(ss) {
  var provSheet = ss.getSheetByName("Providers_Directory");
  if (!provSheet) {
    provSheet = ss.insertSheet("Providers_Directory");
    provSheet.getRange(1, 1, 1, 9).setValues([["Provider ID", "Country", "Provider Name", "Status", "Escalation Method", "Portal URL / Group Link", "Contact Phones", "Support Email", "Notes"]]);
  }
  var brandSheet = ss.getSheetByName("Brands_Directory");
  if (!brandSheet) {
    brandSheet = ss.insertSheet("Brands_Directory");
    brandSheet.getRange(1, 1, 1, 5).setValues([["Brand ID", "Country", "Brand Name", "Category", "Status"]]);
  }
  var chSheet = ss.getSheetByName("Comms_Channels");
  if (!chSheet) {
    chSheet = ss.insertSheet("Comms_Channels");
    chSheet.getRange(1, 1, 1, 5).setValues([["Channel ID", "Platform", "Channel Name", "Link URL", "Scope & Usage"]]);
  }
}

// =============================================================================
// 2. LIVE CODE STUDIO & AUTHENTICATION (@maxab.io STRICT DOMAIN LOCK)
// =============================================================================
function webGetProjectCodeFiles(userEmail) {
  if (!isUserSuperAdmin_(userEmail)) {
    return JSON.stringify({ success: false, message: "⛔ Access Denied: Live Code Studio is strictly restricted to the Super Admin." });
  }
  var scriptId = ScriptApp.getScriptId();
  var ideUrl = "https://script.google.com/d/" + scriptId + "/edit";
  try {
    var url = "https://script.googleapis.com/v1/projects/" + scriptId + "/content";
    var res = UrlFetchApp.fetch(url, {
      method: "get",
      headers: { Authorization: "Bearer " + ScriptApp.getOAuthToken() },
      muteHttpExceptions: true
    });
    if (res.getResponseCode() !== 200) {
      return JSON.stringify({ success: false, ideUrl: ideUrl, needsApiEnable: true, message: "⚠️ Click 'Open Direct Apps Script IDE' above to edit immediately." });
    }
    var json = JSON.parse(res.getContentText());
    return JSON.stringify({ success: true, ideUrl: ideUrl, files: json.files || [] });
  } catch (e) {
    return JSON.stringify({ success: false, ideUrl: ideUrl, needsApiEnable: true, message: "⚠️ " + e.toString() });
  }
}

function webSaveAndDeployProjectCode(filesArray, userEmail) {
  if (!isUserSuperAdmin_(userEmail)) return { success: false, message: "⛔ Access Denied." };
  var scriptId = ScriptApp.getScriptId();
  var token = ScriptApp.getOAuthToken();
  var headers = { Authorization: "Bearer " + token, "Content-Type": "application/json" };
  try {
    var putRes = UrlFetchApp.fetch("https://script.googleapis.com/v1/projects/" + scriptId + "/content", {
      method: "put", headers: headers, payload: JSON.stringify({ files: filesArray }), muteHttpExceptions: true
    });
    if (putRes.getResponseCode() !== 200) return { success: false, message: "❌ Failed to save files: " + putRes.getContentText() };
    var verRes = UrlFetchApp.fetch("https://script.googleapis.com/v1/projects/" + scriptId + "/versions", {
      method: "post", headers: headers, payload: JSON.stringify({ description: "Updated via In-App Live Code Studio by " + userEmail }), muteHttpExceptions: true
    });
    var verNum = JSON.parse(verRes.getContentText()).versionNumber;
    return { success: true, message: "✅ Code saved & Version v" + verNum + " created!" };
  } catch (e) {
    return { success: false, message: "❌ Error: " + e.toString() };
  }
}

function sendAccountOTP(email) {
  email = (email || "").toString().trim().toLowerCase();
  if (!email) return { success: false, message: "Please enter your email address first." };
  if (!isMaxabEmail_(email)) {
    return { success: false, message: "⛔ Access Restricted: Only @maxab.io corporate email addresses are permitted." };
  }
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var usersSheet = ss.getSheetByName("Users_Access");
  if (!usersSheet || usersSheet.getLastRow() <= 1) return { success: false, message: "Directory is empty." };
  var data = usersSheet.getRange(2, 1, usersSheet.getLastRow() - 1, Math.max(usersSheet.getLastColumn(), 13)).getValues();
  for (var i = 0; i < data.length; i++) {
    if ((data[i][2] || "").toString().trim().toLowerCase() === email) {
      var otpCode = Math.floor(100000 + Math.random() * 900000).toString();
      usersSheet.getRange(i + 2, 10).setValue(otpCode);
      pushNotificationAndEmail_(email, "Verification Code (" + otpCode + ")", "Your 6-digit verification code for Tech Support Team Portal is:\n\n" + otpCode, "auth", true, "-", "Auth");
      safeWriteMasterLog_("Auth_ActAs", "OTP Requested", "Success", "Sent OTP to " + email, data[i][0], "OTP Sent", "-", "-", "Normal", "Auth_ActAs");
      return { success: true, message: "✅ 6-digit verification code sent to " + email };
    }
  }
  return { success: false, message: "❌ Email not found in the directory." };
}

function verifyOTPCodeOnly(email, otp) {
  email = (email || "").toString().trim().toLowerCase();
  otp = (otp || "").toString().trim();
  if (!email || !otp) return { success: false, message: "Enter both email and 6-digit OTP code." };
  if (!isMaxabEmail_(email)) {
    return { success: false, message: "⛔ Access Restricted: Only @maxab.io corporate email addresses are permitted." };
  }
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var usersSheet = ss.getSheetByName("Users_Access");
  var data = usersSheet.getRange(2, 1, usersSheet.getLastRow() - 1, Math.max(usersSheet.getLastColumn(), 13)).getValues();
  for (var i = 0; i < data.length; i++) {
    if ((data[i][2] || "").toString().trim().toLowerCase() === email) {
      var savedOtp = (data[i][9] || "").toString().trim();
      if (savedOtp === "" || savedOtp !== otp) return { success: false, message: "❌ Invalid OTP code. Please check your Gmail." };
      return { success: true, message: "✅ Code verified! Now create your strong password below." };
    }
  }
  return { success: false, message: "User not found." };
}

function setVerifiedPassword(email, otp, newPassword, confirmPassword) {
  email = (email || "").toString().trim().toLowerCase();
  otp = (otp || "").toString().trim();
  if (!isMaxabEmail_(email)) {
    return { success: false, message: "⛔ Access Restricted: Only @maxab.io corporate email addresses are permitted." };
  }
  if (newPassword !== confirmPassword) return { success: false, message: "❌ Passwords do not match." };
  var pwdErr = validateStrongPassword_(newPassword);
  if (pwdErr) return { success: false, message: "⚠️ " + pwdErr };
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var usersSheet = ss.getSheetByName("Users_Access");
  var data = usersSheet.getRange(2, 1, usersSheet.getLastRow() - 1, Math.max(usersSheet.getLastColumn(), 13)).getValues();
  for (var i = 0; i < data.length; i++) {
    if ((data[i][2] || "").toString().trim().toLowerCase() === email) {
      var savedOtp = (data[i][9] || "").toString().trim();
      if (savedOtp === "" || savedOtp !== otp) return { success: false, message: "❌ OTP expired. Request a new one." };
      var r = i + 2;
      usersSheet.getRange(r, 8).setValue(hashPassword_(newPassword));
      usersSheet.getRange(r, 9).setValue("Active");
      usersSheet.getRange(r, 10).setValue("");
      safeWriteMasterLog_("Auth_ActAs", "Password Set", "Success", "Password set for " + email, data[i][0], "Active", "-", "-", "Normal", "Auth_ActAs");
      return { success: true, message: "✅ Strong password saved! You can now sign in." };
    }
  }
  return { success: false, message: "User not found." };
}

function loginWebUser(email, password) {
  email = (email || "").toString().trim().toLowerCase();
  if (!email || !password) return { success: false, message: "Enter email and password." };
  if (!isMaxabEmail_(email)) {
    return { success: false, message: "⛔ Access Restricted: Only @maxab.io corporate email addresses are permitted." };
  }
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var usersSheet = ss.getSheetByName("Users_Access");
  if (!usersSheet || usersSheet.getLastRow() <= 1) return { success: false, message: "Users_Access directory is empty." };
  var data = usersSheet.getRange(2, 1, usersSheet.getLastRow() - 1, Math.max(usersSheet.getLastColumn(), 13)).getValues();
  var hashed = hashPassword_(password);
  for (var i = 0; i < data.length; i++) {
    if ((data[i][2] || "").toString().trim().toLowerCase() === email) {
      var st = (data[i][8] || "").toString().trim();
      var savedHash = (data[i][7] || "").toString().trim();
      if (st === "Suspended") return { success: false, message: "⛔ Account suspended." };
      if (!savedHash || st === "Pending Activation") return { success: false, message: "⚠️ Account pending activation. Use 'Activate / Reset Password'." };
      if (savedHash !== hashed) return { success: false, message: "❌ Incorrect password." };
      var perms = {};
      try { perms = JSON.parse((data[i][6] || "{}").toString()); } catch (e) {}
      var roleName = (data[i][5] || "Engineer").toString().trim();
      if (roleName === "Agent") roleName = "Engineer";
      var teamName = (data[i][12] || (roleName === "Product Team" ? "Other" : "Tech Support Team")).toString().trim();

      var userProfile = {
        userId: (data[i][0] || "").toString(),
        fullName: (data[i][1] || "").toString(),
        email: email,
        phone: (data[i][3] || "").toString(),
        jobTitle: (data[i][4] || "").toString(),
        roleName: roleName,
        teamName: teamName,
        permissions: perms,
        status: st,
        avatarUrl: (data[i][10] || "").toString(),
        workspace: (data[i][11] || "MaxAB Tech Support Team").toString(),
        ideUrl: roleName === "Super Admin" ? ("https://script.google.com/d/" + ScriptApp.getScriptId() + "/edit") : ""
      };
      safeWriteMasterLog_("Auth_ActAs", "Portal Login", "Success", "Logged in: " + email, userProfile.userId, "Logged In", "-", "-", "Normal", "Auth_ActAs");
      return { success: true, user: userProfile };
    }
  }
  return { success: false, message: "❌ Email not found in directory." };
}

// =============================================================================
// 3. STRICT SHIFT LOCK & ENTERPRISE STATE READER
// =============================================================================
function assertUserOnActiveShift_(userEmail) {
  if (isUserSuperAdmin_(userEmail)) return "";
  var props = PropertiesService.getScriptProperties();
  if (props.getProperty("ACTIVE_STATUS") !== "ACTIVE") {
    return "⛔ Action Locked: No shift is currently active. Start your scheduled shift first.";
  }
  var uLower = (userEmail || "").toString().trim().toLowerCase();
  var ag1 = (props.getProperty("ACTIVE_AGENT") || "").toLowerCase();
  var ag2 = (props.getProperty("ACTIVE_AGENT_2") || "").toLowerCase();
  if (uLower !== ag1 && uLower !== ag2) {
    return "⛔ Strict Shift Lock: Only the active on-duty engineer(s) (" + ag1 + (ag2 ? " & " + ag2 : "") + ") can create, update, or close items during this shift.";
  }
  return "";
}

function dispatchDuePreparedRoutines_(ss, tasksSheet, now) {
  if (!tasksSheet || tasksSheet.getLastRow() <= 1) return;
  var props = PropertiesService.getScriptProperties();
  var activeStatus = props.getProperty("ACTIVE_STATUS") || "LOGGED_OUT";
  var activeShift = props.getProperty("ACTIVE_SHIFT") || "";
  var activeShiftId = props.getProperty("ACTIVE_SHIFT_ID") || "";
  var activeAgent = props.getProperty("ACTIVE_AGENT") || "";

  var todayStr = fmtCairo_(now, "yyyy-MM-dd");
  var nowTimeStr = fmtCairo_(now, "HH:mm");
  var dayNames = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];
  var todayDayName = dayNames[now.getDay()];
  var todayDayOfMonth = parseInt(fmtCairo_(now, "d"), 10).toString();
  var cols = Math.max(tasksSheet.getLastColumn(), 25);
  var data = tasksSheet.getRange(2, 1, tasksSheet.getLastRow() - 1, cols).getValues();

  for (var i = 0; i < data.length; i++) {
    var pId = (data[i][0] || "").toString().trim();
    var wType = (data[i][13] || "").toString().trim();
    var st = (data[i][11] || "").toString().trim();
    if (!pId || wType !== "RTN-Parent" || st !== "Prepared") continue;

    var assignedShift = (data[i][6] || "Morning").toString().trim();
    var meta = {};
    try { meta = JSON.parse((data[i][17] || "{}").toString()); } catch (e) {}
    var nextRunDate = meta.nextRunDate || todayStr;
    var runTime = meta.runTime || "00:00";
    var lastDispatchedDate = meta.lastDispatchedDate || "";

    if (lastDispatchedDate === todayStr) continue;

    var isDueToday = false;
    if (meta.recurrence === "Once") {
      isDueToday = (nextRunDate < todayStr || (nextRunDate === todayStr && nowTimeStr >= runTime));
    } else if (meta.frequency === "Daily") {
      isDueToday = (nowTimeStr >= runTime);
    } else if (meta.frequency === "Weekly") {
      var daysArr = meta.selectedDays || [];
      isDueToday = (daysArr.indexOf(todayDayName) !== -1 && nowTimeStr >= runTime);
    } else if (meta.frequency === "Monthly") {
      var datesArr = (meta.selectedDates || "").toString().split(",").map(function(x) { return x.trim(); });
      isDueToday = (datesArr.indexOf(todayDayOfMonth) !== -1 && nowTimeStr >= runTime);
    } else {
      isDueToday = (nextRunDate < todayStr || (nextRunDate === todayStr && nowTimeStr >= runTime));
    }

    if (!isDueToday) continue;

    var isTargetShiftRunning = (activeStatus === "ACTIVE" && activeShift === assignedShift);
    if (!isTargetShiftRunning) continue;

    var isOvertimeTemp = activeShiftId.indexOf("-TMP") !== -1;
    var scheduledDt = new Date(todayStr + "T" + runTime + ":00");
    var delayMins = !isNaN(scheduledDt.getTime()) ? Math.max(0, Math.floor((now.getTime() - scheduledDt.getTime()) / 60000)) : 0;

    var childId = getNextChildRtnId_(tasksSheet, pId);
    var title = (data[i][3] || "Routine").toString();
    var desc = (data[i][4] || "").toString();
    var prio = (data[i][7] || "Normal").toString();
    var country = (data[i][16] || "Egypt").toString();
    var creatorEm = (data[i][14] || "").toString();
    var creatorNm = (data[i][24] || creatorEm).toString();
    var nowStr = fmtCairo_(now, "MM/dd/yyyy hh:mm a");

    var assigneeDisplay = assignedShift;
    var spawnAction = "Triggered from Parent (" + pId + ")";
    var spawnNote = desc;

    if (isOvertimeTemp) {
      assigneeDisplay = assignedShift + " [Overtime Temp: " + activeAgent + "]";
      spawnAction = "Spawned during Overtime Temp (" + activeShiftId + ")";
      spawnNote = "[Overtime Coverage by " + activeAgent + " for " + assignedShift + "] " + desc;
    } else if (delayMins >= 10) {
      spawnAction = "Delayed Spawn (+" + delayMins + "m late due to delayed " + assignedShift + " shift start)";
      spawnNote = "[⚠️ Delayed Spawn: +" + delayMins + " mins after scheduled " + runTime + " due to late shift start] " + desc;
    }

    var tl = [{ at: nowStr, by: "System Scheduler", creatorEmail: creatorEm, shift: assignedShift, action: spawnAction, note: spawnNote }];

    tasksSheet.appendRow([
      childId, now, pId, title, spawnNote, "Prepared (" + pId + ")", assigneeDisplay, prio,
      "Complete routine checklist", "", "Routine Execution", "Pending", 0, "RTN",
      creatorEm, JSON.stringify(tl), country, "{}", "{}", "[]", "-", "-", pId, 1, creatorNm
    ]);

    meta.lastDispatchedDate = todayStr;
    if (meta.recurrence === "Once") {
      tasksSheet.getRange(i + 2, 12).setValue("Stopped (Completed Once)");
    } else {
      var nextD = new Date(now.getTime() + 86400000);
      meta.nextRunDate = fmtCairo_(nextD, "yyyy-MM-dd");
    }
    tasksSheet.getRange(i + 2, 18).setValue(JSON.stringify(meta));

    pushNotificationAndEmail_("ALL_TEAM", "⏰ Routine Task Added to " + assignedShift + " (" + childId + ")",
      "Scheduled Routine [" + title + "] (" + childId + ") is now active on " + assigneeDisplay + ".", "tab-work", false, childId, "Routine_Task");
  }
}

function getFullEnterpriseState(userEmail) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    ensureV83UpgradesAndBackfill_(ss);
    ensureV9Upgrades_(ss);
    ensureReferenceDataSeeded_(ss);
    normalizeLegacyTasksTo1Based_(ss);

    var props = PropertiesService.getScriptProperties();
    var now = new Date();
    var todayStr = fmtCairo_(now, "yyyy-MM-dd");
    var cairoNowDisplay = fmtCairo_(now, "MM/dd/yyyy hh:mm a");
    var uEmailLower = (userEmail || "").toString().trim().toLowerCase();

    syncActiveShiftFromHistoryIfNeeded_(ss, props);

    var tasksSheet = ss.getSheetByName("Tasks_Board");
    dispatchDuePreparedRoutines_(ss, tasksSheet, now);

    var testRefIds = {};
    var logSheet = ss.getSheetByName("Master_System_Log");
    if (logSheet && logSheet.getLastRow() > 1) {
      var lCols = Math.max(logSheet.getLastColumn(), 14);
      var lData = logSheet.getRange(2, 1, logSheet.getLastRow() - 1, lCols).getValues();
      for (var lg = 0; lg < lData.length; lg++) {
        var tag = (lData[lg][13] || "Normal").toString().trim();
        var rId = (lData[lg][9] || "").toString().trim();
        if (tag === "Test" && rId && rId !== "-") testRefIds[rId] = true;
      }
    }

    var activeStatus      = props.getProperty("ACTIVE_STATUS") || "LOGGED_OUT";
    var activeAgent       = props.getProperty("ACTIVE_AGENT") || "";
    var activeAgent2      = props.getProperty("ACTIVE_AGENT_2") || "";
    var activeShift       = props.getProperty("ACTIVE_SHIFT") || "";
    var activeShiftId     = props.getProperty("ACTIVE_SHIFT_ID") || "-";
    var startMsStr        = props.getProperty("ACTIVE_SHIFT_START_MS") || "";
    var startMsNum        = startMsStr ? parseInt(startMsStr, 10) : 0;
    var endMsStr          = props.getProperty("SHIFT_END_MS") || "";
    var endMsNum          = endMsStr ? parseInt(endMsStr, 10) : 0;
    var endFormatted      = endMsNum ? fmtCairo_(new Date(endMsNum), "hh:mm a") : "-";
    var nextReady         = props.getProperty("NEXT_SHIFT_READY") === "true";
    var nextReadyBy       = props.getProperty("NEXT_SHIFT_READY_BY") || "";
    var nextReadyEmail    = props.getProperty("NEXT_SHIFT_READY_EMAIL") || "";
    var nextReadyAt       = props.getProperty("NEXT_SHIFT_READY_AT") || "";
    var tempChainCount    = parseInt(props.getProperty("TEMP_CHAIN_COUNT") || "0", 10);
    var delayedPrimary    = props.getProperty("PRIMARY_DELAYED_AGENT") || "";
    var draftBriefJson    = props.getProperty("ENG1_BRIEF_DRAFT_JSON") || "";
    var hoSubmittedReady  = props.getProperty("HO_SUBMITTED_AWAITING_END") === "true";
    var draftBriefObj     = null;
    try { if (draftBriefJson) draftBriefObj = JSON.parse(draftBriefJson); } catch (e) {}

    // 1. Team & RBAC
    var teamList = [];
    var scheduleOwner = null, docOwner = null, managerUser = null;
    var usersSheet = ss.getSheetByName("Users_Access");
    if (usersSheet && usersSheet.getLastRow() > 1) {
      var uData = usersSheet.getRange(2, 1, usersSheet.getLastRow() - 1, Math.max(usersSheet.getLastColumn(), 13)).getValues();
      for (var u = 0; u < uData.length; u++) {
        if (!uData[u][0]) continue;
        var pObj = {};
        try { pObj = JSON.parse((uData[u][6] || "{}").toString()); } catch (e) {}
        var rName = (uData[u][5] || "Engineer").toString().trim();
        if (rName === "Agent") rName = "Engineer";
        var jTitle = (uData[u][4] || "").toString().trim();
        var tName = (uData[u][12] || (rName === "Product Team" ? "Other" : "Tech Support Team")).toString().trim();
        var isManagerRole = (rName === "Manager" || jTitle.toLowerCase().indexOf("manager") !== -1);
        var isExternalRole = (tName === "Other" || rName === "Product Team" || rName === "External Team");

        var member = {
          userId: (uData[u][0] || "").toString(),
          fullName: (uData[u][1] || "").toString(),
          email: (uData[u][2] || "").toString().trim().toLowerCase(),
          phone: (uData[u][3] || "").toString(),
          jobTitle: jTitle,
          roleName: rName,
          teamName: tName,
          isOperationalEngineer: (!isManagerRole && !isExternalRole),
          permissions: pObj,
          status: (uData[u][8] || "Active").toString(),
          avatarUrl: (uData[u][10] || "").toString()
        };
        teamList.push(member);
        if (pObj.schedule && pObj.schedule.isScheduleOwner) scheduleOwner = member;
        if (pObj.guidelines && pObj.guidelines.isDocOwner) docOwner = member;
        if (isManagerRole || (pObj.schedule && pObj.schedule.approve)) managerUser = member;
      }
    }

    var currentUserObj = teamList.filter(function(m) { return m.email === uEmailLower; })[0];
    var operationalTeam = teamList.filter(function(m) { return m.isOperationalEngineer; });
    var isSuperAdmin = currentUserObj && currentUserObj.roleName === "Super Admin";
    var isManagementViewer = currentUserObj && (
      isSuperAdmin ||
      currentUserObj.roleName === "Manager" ||
      currentUserObj.jobTitle.toLowerCase().indexOf("manager") !== -1 ||
      (currentUserObj.permissions && currentUserObj.permissions.admin && currentUserObj.permissions.admin.override)
    );
    var canViewNotifAudit = currentUserObj && (
      isSuperAdmin ||
      (currentUserObj.permissions && currentUserObj.permissions.management && currentUserObj.permissions.management.notifAudit)
    );

    // 2. Tasks Board
    var tasksList = [];
    var existingParentIds = {};
    var uniqueChildRoutines = {};
    var childCountByParent = {};

    if (tasksSheet && tasksSheet.getLastRow() > 1) {
      var tData = tasksSheet.getRange(2, 1, tasksSheet.getLastRow() - 1, Math.max(tasksSheet.getLastColumn(), 25)).getValues();
      for (var t = 0; t < tData.length; t++) {
        var tId = (tData[t][0] || "").toString().trim();
        if (!tId) continue;
        var createdDate = tData[t][1] instanceof Date ? tData[t][1] : new Date(tData[t][1]);
        var validDate = !isNaN(createdDate.getTime());
        var ageMins = validDate ? Math.max(0, Math.floor((now.getTime() - createdDate.getTime()) / 60000)) : 0;
        var ageLabel = ageMins < 60 ? (ageMins + "m") : (Math.floor(ageMins / 60) + "h " + (ageMins % 60) + "m");

        var tTl = [], schedMeta = {}, srcDetails = {}, wfSteps = [];
        try { tTl = JSON.parse((tData[t][15] || "[]").toString()); } catch (e) {}
        try { schedMeta = JSON.parse((tData[t][17] || "{}").toString()); } catch (e) {}
        try { srcDetails = JSON.parse((tData[t][18] || "{}").toString()); } catch (e) {}
        try { wfSteps = JSON.parse((tData[t][19] || "[]").toString()); } catch (e) {}

        var rawWt = (tData[t][13] || "TSK").toString().trim();
        var stStr = (tData[t][11] || "Pending").toString().trim();
        if (rawWt !== "RTN-Parent") {
          if (tId.indexOf("RTN-") === 0 && tId.indexOf(".") === -1 && tId.indexOf("#") === -1 && (stStr === "Prepared" || stStr.indexOf("Stopped") === 0)) rawWt = "RTN-Parent";
          else if (tId.indexOf("RTN-") === 0) rawWt = "RTN";
          else if (tId.indexOf("TM-") === 0) rawWt = "TM";
          else if (tId.indexOf("PRJ-") === 0) rawWt = "PRJ";
          else if (tId.indexOf("HND-") === 0) rawWt = "HND";
        }

        var creatorEmStr = (tData[t][14] || "").toString().trim();
        var creatorNmStr = (rawWt === "HND") ? "System" : (tData[t][24] || "").toString().trim();
        if (!creatorNmStr && creatorEmStr) {
          var foundU = teamList.filter(function(m) { return m.email === creatorEmStr.toLowerCase(); })[0];
          creatorNmStr = foundU ? foundU.fullName : creatorEmStr;
        }

        var parentIdVal = (tData[t][22] || "").toString().trim();
        if (rawWt === "RTN-Parent") {
          existingParentIds[tId] = true;
        } else if (rawWt === "RTN" && parentIdVal) {
          childCountByParent[parentIdVal] = (childCountByParent[parentIdVal] || 0) + 1;
          if (!uniqueChildRoutines[parentIdVal]) {
            uniqueChildRoutines[parentIdVal] = {
              parentId: parentIdVal,
              timestamp: validDate ? fmtCairo_(createdDate, "MM/dd/yyyy hh:mm a") : "",
              dateOnly: validDate ? fmtCairo_(createdDate, "yyyy-MM-dd") : "",
              provider: (tData[t][3] || "Routine").toString(),
              description: (tData[t][4] || "").toString(),
              assignedTo: (tData[t][6] || "Morning").toString(),
              priority: (tData[t][7] || "Normal").toString(),
              country: (tData[t][16] || "Egypt").toString(),
              mentions: creatorEmStr,
              createdByName: creatorNmStr || "System"
            };
          }
        }

        tasksList.push({
          taskId: tId,
          isTest: !!testRefIds[tId],
          timestamp: validDate ? fmtCairo_(createdDate, "MM/dd/yyyy hh:mm a") : (tData[t][1] || "").toString(),
          dateOnly: validDate ? fmtCairo_(createdDate, "yyyy-MM-dd") : "",
          ageMins: ageMins, ageLabel: ageLabel,
          ticketRef: (tData[t][2] || "-").toString(), provider: (tData[t][3] || "-").toString(),
          description: (tData[t][4] || "").toString(), handedFrom: (tData[t][5] || "").toString(),
          assignedTo: (tData[t][6] || "").toString(), priority: (tData[t][7] || "Normal").toString(),
          actionStep: (tData[t][8] || "-").toString(), notes: (tData[t][9] || "").toString(),
          reason: (tData[t][10] || "-").toString(), status: stStr,
          changesCount: parseInt(tData[t][12], 10) || 0, workType: rawWt,
          mentions: creatorEmStr, createdByName: creatorNmStr || "-",
          timeline: tTl,
          country: (tData[t][16] || "Egypt").toString(), scheduleMeta: schedMeta,
          sourceDetails: srcDetails, workflowSteps: wfSteps,
          attachmentInfo: (tData[t][20] || "-").toString(), windowInfo: (tData[t][21] || "-").toString(),
          parentTaskId: parentIdVal,
          itemsCount: parseInt(tData[t][23], 10) || 1,
          generatedChildrenCount: 0
        });
      }

      Object.keys(uniqueChildRoutines).forEach(function(pid) {
        if (!existingParentIds[pid]) {
          var uRtn = uniqueChildRoutines[pid];
          tasksList.push({
            taskId: pid, isTest: false, timestamp: uRtn.timestamp, dateOnly: uRtn.dateOnly,
            ageMins: 0, ageLabel: "Active", ticketRef: "-", provider: uRtn.provider,
            description: uRtn.description, handedFrom: "System", assignedTo: uRtn.assignedTo,
            priority: uRtn.priority, actionStep: "Recurring Routine", notes: "", reason: "RTN",
            status: "Prepared", changesCount: 0, workType: "RTN-Parent",
            mentions: uRtn.mentions, createdByName: uRtn.createdByName, timeline: [],
            country: uRtn.country, scheduleMeta: { recurrence: "Recurring", frequency: "Daily", scheduleDetail: "Daily", nextRunDate: todayStr, runTime: "10:00" },
            sourceDetails: {}, workflowSteps: [], attachmentInfo: "-", windowInfo: "-", parentTaskId: "-", itemsCount: 1,
            generatedChildrenCount: childCountByParent[pid] || 0
          });
        }
      });

      tasksList.forEach(function(tk) {
        if (tk.workType === "RTN-Parent") {
          tk.generatedChildrenCount = childCountByParent[tk.taskId] || 0;
        }
      });
    }

    // 3. System Ownerships
    var ownershipsList = [];
    var ownSheet = ss.getSheetByName("System_Ownerships");
    if (ownSheet && ownSheet.getLastRow() > 1) {
      var ownData = ownSheet.getRange(2, 1, ownSheet.getLastRow() - 1, 14).getValues();
      for (var ow = 0; ow < ownData.length; ow++) {
        if (!ownData[ow][0]) continue;
        var pEmLower = (ownData[ow][3] || "-").toString().trim().toLowerCase();
        var ownTitleStr = (ownData[ow][1] || "").toString();
        var reqRecv = 0, reqExec = 0;
        tasksList.forEach(function(tk) {
          if (tk.assignedTo.toLowerCase().indexOf(pEmLower) !== -1 || tk.provider.toLowerCase().indexOf(ownTitleStr.toLowerCase()) !== -1) {
            reqRecv++;
            if (tk.status === "Resolved" || tk.status === "Closed") reqExec++;
          }
        });
        ownershipsList.push({
          ownCode: ownData[ow][0].toString(), title: ownTitleStr, category: (ownData[ow][2] || "").toString(),
          primaryEmail: pEmLower, primaryName: (ownData[ow][4] || "Unassigned").toString(),
          backupEmail: (ownData[ow][5] || "-").toString(), backupName: (ownData[ow][6] || "None").toString(),
          approverRole: (ownData[ow][7] || "Manager").toString(), reviewFreq: (ownData[ow][8] || "Monthly").toString(),
          slaPriority: (ownData[ow][9] || "High").toString(), adminOverride: (ownData[ow][10] || "Yes (Super Admin)").toString(),
          status: (ownData[ow][11] || "Active").toString(), details: (ownData[ow][12] || "-").toString(),
          ownerRequestsReceived: reqRecv, ownerRequestsCompleted: reqExec
        });
      }
    }

    // 4. Providers, Brands & Channels
    var providersList = [];
    var provSheet = ss.getSheetByName("Providers_Directory");
    if (provSheet && provSheet.getLastRow() > 1) {
      var prData = provSheet.getRange(2, 1, provSheet.getLastRow() - 1, Math.max(provSheet.getLastColumn(), 9)).getValues();
      for (var pr = 0; pr < prData.length; pr++) {
        if (!prData[pr][0]) continue;
        providersList.push({ providerId: prData[pr][0].toString().trim(), country: (prData[pr][1] || "").toString().trim(), name: (prData[pr][2] || "").toString().trim(), status: (prData[pr][3] || "Active").toString().trim(), method: (prData[pr][4] || "").toString().trim(), link: (prData[pr][5] || "-").toString().trim(), phones: (prData[pr][6] || "-").toString().trim(), email: (prData[pr][7] || "-").toString().trim(), notes: (prData[pr][8] || "-").toString().trim() });
      }
    }

    var brandsList = [];
    var brandSheet = ss.getSheetByName("Brands_Directory");
    if (brandSheet && brandSheet.getLastRow() > 1) {
      var bData = brandSheet.getRange(2, 1, brandSheet.getLastRow() - 1, Math.max(brandSheet.getLastColumn(), 5)).getValues();
      for (var b = 0; b < bData.length; b++) {
        if (!bData[b][0]) continue;
        brandsList.push({ brandId: bData[b][0].toString().trim(), country: (bData[b][1] || "").toString().trim(), name: (bData[b][2] || "").toString().trim(), category: (bData[b][3] || "").toString().trim(), status: (bData[b][4] || "Active").toString().trim() });
      }
    }

    var channelsList = [];
    var chSheet = ss.getSheetByName("Comms_Channels");
    if (chSheet && chSheet.getLastRow() > 1) {
      var chData = chSheet.getRange(2, 1, chSheet.getLastRow() - 1, Math.max(chSheet.getLastColumn(), 5)).getValues();
      for (var c = 0; c < chData.length; c++) {
        if (!chData[c][0]) continue;
        channelsList.push({ channelId: chData[c][0].toString().trim(), platform: (chData[c][1] || "").toString().trim(), name: (chData[c][2] || "").toString().trim(), link: (chData[c][3] || "-").toString().trim(), usage: (chData[c][4] || "-").toString().trim() });
      }
    }

    // 5. Handover Reports
    var handoverReports = [];
    var handoverById = {};
    var hoSheet = ss.getSheetByName("Shift_Handover_Reports");
    if (hoSheet && hoSheet.getLastRow() > 1) {
      var hoData = hoSheet.getRange(2, 1, hoSheet.getLastRow() - 1, Math.max(hoSheet.getLastColumn(), 27)).getValues();
      for (var h = hoData.length - 1; h >= 0 && handoverReports.length < 150; h--) {
        var rId = (hoData[h][0] || "").toString().trim();
        if (!rId) continue;
        var waArr = [], slkArr = [], stabObj = {}, reasonsObj = {}, briefChk = [];
        try { waArr = JSON.parse(hoData[h][9] || "[]"); } catch (e) {}
        try { slkArr = JSON.parse(hoData[h][10] || "[]"); } catch (e) {}
        try { stabObj = JSON.parse(hoData[h][12] || "{}"); } catch (e) {}
        try { reasonsObj = JSON.parse(hoData[h][19] || "{}"); } catch (e) {}
        try { briefChk = JSON.parse(hoData[h][20] || "[]"); } catch (e) {}
        var mmCount = briefChk.filter(function(c) { return c && c.verified === false; }).length;
        if (mmCount === 0 && (hoData[h][13] || "").toString().indexOf("Mismatch") !== -1) mmCount = 1;

        var repObj = {
          reportId: rId,
          timestamp: fmtCairo_(hoData[h][1], "MM/dd/yyyy hh:mm a"),
          dateOnly: fmtCairo_(hoData[h][1], "yyyy-MM-dd"),
          fromShift: (hoData[h][2] || "").toString(), fromAgent: (hoData[h][3] || "").toString(), toShift: (hoData[h][4] || "").toString(),
          maxAnother: hoData[h][5] || 0, maxOur: hoData[h][6] || 0, jiraNew: hoData[h][7] || 0, jiraAssigned: hoData[h][8] || 0,
          whatsappItems: waArr, slackItems: slkArr, stabilityStatus: (hoData[h][11] || "").toString(),
          stabilityDetails: stabObj, signOffStatus: (hoData[h][13] || "").toString(),
          receivedBy: (hoData[h][14] || "").toString(), receiverComment: (hoData[h][15] || "").toString(),
          managerMentioned: (hoData[h][16] || "").toString(), jiraFintechAck: hoData[h][17] || 0,
          jiraFintechOpen: hoData[h][18] || 0, countersReasons: reasonsObj, briefChecklist: briefChk,
          mismatchCount: mmCount,
          eng1Email: (hoData[h][21] || "").toString().trim().toLowerCase(),
          eng2Email: (hoData[h][22] || "").toString().trim().toLowerCase(),
          eng2Status: (hoData[h][23] || "").toString(),
          mismatchVerdict: (hoData[h][24] || (String(hoData[h][13]).indexOf("Mismatch") !== -1 ? "Pending Review" : "N/A")).toString(),
          mismatchReviewedBy: (hoData[h][25] || "-").toString(),
          mismatchScreenshot: (hoData[h][26] || "").toString()
        };
        handoverReports.push(repObj);
        handoverById[rId] = repObj;
      }
    }

    // 6. Personal & Manager Alerts (Strictly isolated to owner)
    var myPersonalAlerts = [];
    var pAlSheet = ss.getSheetByName("Personal_Alerts");
    if (pAlSheet && pAlSheet.getLastRow() > 1) {
      var paData = pAlSheet.getRange(2, 1, pAlSheet.getLastRow() - 1, Math.max(pAlSheet.getLastColumn(), 10)).getValues();
      for (var pa = paData.length - 1; pa >= 0; pa--) {
        if (!paData[pa][0]) continue;
        var ownerEm = (paData[pa][2] || "").toString().trim().toLowerCase();
        if (ownerEm !== uEmailLower) continue;

        var alSource = (paData[pa][8] || "Personal Alert").toString().trim();
        var alStatus = (paData[pa][7] || "Active").toString().trim();
        var ringHist = [];
        try { ringHist = JSON.parse((paData[pa][9] || "[]").toString()); } catch (e) {}
        var trigMs = paData[pa][6] instanceof Date ? paData[pa][6].getTime() : new Date(paData[pa][6]).getTime();
        myPersonalAlerts.push({
          alertId: paData[pa][0].toString(), ownerEmail: ownerEm, title: (paData[pa][3] || "").toString(),
          country: (paData[pa][4] || "Egypt").toString(), details: (paData[pa][5] || "").toString(),
          triggerMs: isNaN(trigMs) ? 0 : trigMs,
          triggerFormatted: !isNaN(trigMs) ? fmtCairo_(new Date(trigMs), "MM/dd/yyyy hh:mm a") : "-",
          status: alStatus, alertSource: alSource, ringHistory: ringHist
        });
      }
    }

    // 7. Overtimes (Isolated to owner unless Management Viewer)
    var overtimesList = [];
    var otSheet = ss.getSheetByName("Overtimes_Log");
    if (otSheet && otSheet.getLastRow() > 1) {
      var otData = otSheet.getRange(2, 1, otSheet.getLastRow() - 1, Math.max(otSheet.getLastColumn(), 15)).getValues();
      for (var ot = otData.length - 1; ot >= 0; ot--) {
        var otIdStr = (otData[ot][0] || "").toString().trim();
        if (!otIdStr) continue;
        var otAgEm = (otData[ot][2] || "").toString().trim().toLowerCase();
        var otDelEm = (otData[ot][11] || "").toString().trim().toLowerCase();
        if (!isManagementViewer && otAgEm !== uEmailLower && otDelEm !== uEmailLower) continue;

        overtimesList.push({
          otId: otIdStr,
          date: fmtCairo_(otData[ot][1], "yyyy-MM-dd"),
          agentEmail: otAgEm, agentName: (otData[ot][3] || "").toString(),
          shiftId: (otData[ot][4] || "").toString(), baseShift: (otData[ot][5] || "").toString(),
          officialEnd: fmtShiftClockOnly_(otData[ot][6]),
          receiverReadyAt: fmtCairo_(otData[ot][7], "MM/dd/yyyy hh:mm a"),
          actualEnd: fmtShiftClockOnly_(otData[ot][8]),
          minutes: parseInt(otData[ot][9], 10) || 0, reason: (otData[ot][10] || "").toString(),
          delayedPrimaryEmail: otDelEm, delayedPrimaryName: (otData[ot][12] || "-").toString(),
          auditVerdict: (otData[ot][13] || "Pending Review").toString(),
          auditedBy: (otData[ot][14] || "-").toString()
        });
      }
    }
    var otCycle = computeOvertimePayrollCycle_(overtimesList, now);

    // 8. Delays, Emergency Exits & Split Shifts
    var delaysList = [];
    var dlSheet = ss.getSheetByName("Delayed_Ready_Log");
    if (dlSheet && dlSheet.getLastRow() > 1) {
      var dlData = dlSheet.getRange(2, 1, dlSheet.getLastRow() - 1, Math.max(dlSheet.getLastColumn(), 9)).getValues();
      for (var dl = dlData.length - 1; dl >= 0; dl--) {
        if (!dlData[dl][0]) continue;
        var dlEm = (dlData[dl][3] || "").toString().trim().toLowerCase();
        var covEm = (dlData[dl][5] || "").toString().trim().toLowerCase();
        if (!isManagementViewer && dlEm !== uEmailLower && covEm.indexOf(uEmailLower) === -1) continue;

        delaysList.push({
          delayId: dlData[dl][0].toString(),
          date: fmtCairo_(dlData[dl][1], "yyyy-MM-dd"),
          baseShift: (dlData[dl][2] || "").toString(),
          delayedEmail: dlEm, delayedName: (dlData[dl][4] || "").toString(),
          coverEmail: (dlData[dl][5] || "").toString(), shiftCode: (dlData[dl][6] || "").toString(),
          delayMinutes: dlData[dl][7] || 0, notes: (dlData[dl][8] || "").toString()
        });
      }
    }

    var emergencyExitsList = [];
    var exSheet = ss.getSheetByName("Emergency_Exits_Log");
    if (exSheet && exSheet.getLastRow() > 1) {
      var exData = exSheet.getRange(2, 1, exSheet.getLastRow() - 1, Math.max(exSheet.getLastColumn(), 15)).getValues();
      for (var ex = exData.length - 1; ex >= 0; ex--) {
        if (!exData[ex][0]) continue;
        var origEm = (exData[ex][4] || "").toString().trim().toLowerCase();
        var cEm = (exData[ex][11] || "").toString().trim().toLowerCase();
        if (!isManagementViewer && origEm !== uEmailLower && cEm !== uEmailLower) continue;

        emergencyExitsList.push({
          exitId: exData[ex][0].toString(),
          createdAt: fmtCairo_(exData[ex][1], "MM/dd/yyyy hh:mm a"),
          dateOnly: fmtCairo_(exData[ex][1], "yyyy-MM-dd"),
          shiftId: (exData[ex][2] || "").toString(), baseShift: (exData[ex][3] || "").toString(),
          origEmail: origEm, origName: (exData[ex][5] || "").toString(),
          exitType: (exData[ex][6] || "").toString(), reason: (exData[ex][7] || "").toString(),
          details: (exData[ex][8] || "").toString(),
          startTime: fmtCairo_(exData[ex][9], "MM/dd/yyyy hh:mm a"),
          endTime: fmtCairo_(exData[ex][10], "MM/dd/yyyy hh:mm a"),
          coverEmail: cEm, coverName: (exData[ex][12] || "").toString(),
          tempCode: (exData[ex][13] || "").toString(), status: (exData[ex][14] || "").toString()
        });
      }
    }

    var splitShiftsList = [];
    var spSheet = ss.getSheetByName("Split_Shifts_Schedule");
    if (spSheet && spSheet.getLastRow() > 1) {
      var spData = spSheet.getRange(2, 1, spSheet.getLastRow() - 1, Math.max(spSheet.getLastColumn(), 20)).getValues();
      for (var sp = spData.length - 1; sp >= 0; sp--) {
        if (!spData[sp][0]) continue;
        splitShiftsList.push({
          splitId: spData[sp][0].toString(),
          shiftDate: fmtCairo_(spData[sp][2], "yyyy-MM-dd"),
          baseShift: (spData[sp][3] || "").toString(), origEmail: (spData[sp][4] || "").toString(),
          origName: (spData[sp][5] || "").toString(), reason: (spData[sp][6] || "").toString(),
          t1Email: (spData[sp][7] || "").toString(), t1Name: (spData[sp][8] || "").toString(),
          t1Window: (spData[sp][9] || "").toString(), t1Status: (spData[sp][10] || "").toString(),
          t2Email: (spData[sp][11] || "").toString(), t2Name: (spData[sp][12] || "").toString(),
          t2Window: (spData[sp][13] || "").toString(), t2Status: (spData[sp][14] || "").toString(),
          overallStatus: (spData[sp][15] || "").toString(), t3Email: (spData[sp][16] || "-").toString(),
          t3Name: (spData[sp][17] || "-").toString(), t3Window: (spData[sp][18] || "-").toString(),
          t3Status: (spData[sp][19] || "N/A").toString()
        });
      }
    }

    // 8B. History Shifts Aggregator (For Manager & Super Admin)
    var historyShiftsList = [];
    if (isManagementViewer) {
      var histSheet = ss.getSheetByName("Shifts_History");
      if (histSheet && histSheet.getLastRow() > 1) {
        var hData = histSheet.getRange(2, 1, histSheet.getLastRow() - 1, 8).getValues();
        var shiftMap = {};
        var shiftOrder = [];
        for (var hs = 0; hs < hData.length; hs++) {
          var sCode = (hData[hs][1] || "").toString().trim();
          if (!sCode) continue;
          var baseCode = sCode.split("-TMP")[0];
          var evTime = fmtCairo_(hData[hs][0], "MM/dd/yyyy hh:mm a");
          var evDateOnly = fmtCairo_(hData[hs][0], "yyyy-MM-dd");
          var evEng = (hData[hs][2] || "").toString().trim();
          var evShift = (hData[hs][3] || "").toString().trim();
          var evAction = (hData[hs][4] || "").toString().trim();
          var evOutcome = (hData[hs][5] || "").toString().trim();
          var evStatus = (hData[hs][6] || "").toString().trim();
          var evNotes = (hData[hs][7] || "").toString().trim();

          if (!shiftMap[baseCode]) {
            shiftOrder.push(baseCode);
            shiftMap[baseCode] = {
              shiftId: baseCode,
              dateTime: evTime,
              dateOnly: evDateOnly,
              shiftName: evShift,
              engineers: [],
              status: evStatus,
              events: [],
              deliveredBrief: null,
              receivedBrief: null,
              emergencies: [],
              overtimes: []
            };
          }
          var obj = shiftMap[baseCode];
          if (evEng && obj.engineers.indexOf(evEng) === -1) obj.engineers.push(evEng);
          obj.status = evStatus || obj.status;
          obj.events.push({ at: evTime, code: sCode, engineer: evEng, action: evAction, outcome: evOutcome, notes: evNotes });

          if (evNotes.indexOf("Handover REP-") !== -1) {
            var repMatch = evNotes.match(/REP-\d+/);
            if (repMatch && handoverById[repMatch[0]]) {
              obj.deliveredBrief = handoverById[repMatch[0]];
            }
          }
        }

        for (var oi = shiftOrder.length - 1; oi >= 0; oi--) {
          var bId = shiftOrder[oi];
          var sObj = shiftMap[bId];
          if (oi > 0) {
            var prevObj = shiftMap[shiftOrder[oi - 1]];
            if (prevObj && prevObj.deliveredBrief) sObj.receivedBrief = prevObj.deliveredBrief;
          }
          sObj.emergencies = emergencyExitsList.filter(function(e) { return e.shiftId.split("-TMP")[0] === bId; });
          sObj.overtimes = overtimesList.filter(function(o) { return o.shiftId.split("-TMP")[0] === bId; });
          sObj.engineersCount = sObj.engineers.length >= 2 ? 2 : 1;
          var isCurActiveShift = (activeStatus === "ACTIVE" && activeShiftId.split("-TMP")[0] === bId);
          sObj.shiftLifecycleStatus = isCurActiveShift ? "In Progress" : "Closed";
          sObj.briefStatus = sObj.deliveredBrief ? sObj.deliveredBrief.signOffStatus : (isCurActiveShift ? "In Progress" : "No Brief");
          historyShiftsList.push(sObj);
        }
      }
    }

    // 9. Schedule, Rules, Exceptions, Requests, KB, Meetings, Courses, Concerns & Weekly Reports
    var scheduleList = [];
    var scheduledShiftForUser = "", scheduledRoleNum = 0, hasPublishedSchedule = false;
    var schedSheet = ss.getSheetByName("Shift_Schedule");
    if (schedSheet && schedSheet.getLastRow() > 1) {
      var sData = schedSheet.getRange(2, 1, schedSheet.getLastRow() - 1, Math.max(schedSheet.getLastColumn(), 10)).getValues();
      for (var s = 0; s < sData.length; s++) {
        if (!sData[s][0]) continue;
        var dVal = fmtCairo_(sData[s][0], "yyyy-MM-dd");
        var shf = (sData[s][2] || "").toString().trim();
        var eng1 = (sData[s][3] || "").toString().trim();
        var eng2 = (sData[s][4] || "").toString().trim();
        var pub = (sData[s][8] || "Published").toString().trim();
        if (pub === "Published") hasPublishedSchedule = true;
        scheduleList.push({ date: dVal, day: (sData[s][1] || "").toString().trim(), shift: shf, engineer1: eng1, engineer2: eng2, pto1: (sData[s][5] || "").toString().trim(), pto2: (sData[s][6] || "").toString().trim(), notes: (sData[s][7] || "").toString().trim(), publishStatus: pub, approvedBy: (sData[s][9] || "-").toString().trim() });
        if (dVal === todayStr && pub === "Published") {
          if (eng1.toLowerCase().indexOf(uEmailLower) !== -1) { scheduledShiftForUser = shf; scheduledRoleNum = 1; }
          else if (eng2.toLowerCase().indexOf(uEmailLower) !== -1) { scheduledShiftForUser = shf; scheduledRoleNum = 2; }
        }
      }
    }

    var rulesListV7 = [];
    var rV7Sheet = ss.getSheetByName("Schedule_Rules_V7");
    if (rV7Sheet && rV7Sheet.getLastRow() > 1) {
      var rV7Data = rV7Sheet.getRange(2, 1, rV7Sheet.getLastRow() - 1, 7).getValues();
      for (var rv = rV7Data.length - 1; rv >= 0; rv--) {
        if (!rV7Data[rv][0]) continue;
        var cfg = {}; try { cfg = JSON.parse((rV7Data[rv][3] || "{}").toString()); } catch (e) {}
        rulesListV7.push({ ruleCode: rV7Data[rv][0].toString(), ruleName: (rV7Data[rv][1] || "").toString(), ruleType: (rV7Data[rv][2] || "").toString(), config: cfg, status: (rV7Data[rv][4] || "Active").toString() });
      }
    }

    var exceptionsListV7 = [];
    var eV7Sheet = ss.getSheetByName("Schedule_Exceptions_V7");
    if (eV7Sheet && eV7Sheet.getLastRow() > 1) {
      var eV7Data = eV7Sheet.getRange(2, 1, eV7Sheet.getLastRow() - 1, 10).getValues();
      for (var ev = eV7Data.length - 1; ev >= 0; ev--) {
        if (!eV7Data[ev][0]) continue;
        exceptionsListV7.push({ excCode: eV7Data[ev][0].toString(), empEmail: (eV7Data[ev][1] || "").toString(), empName: (eV7Data[ev][2] || "").toString(), excType: (eV7Data[ev][3] || "").toString(), targetShift: (eV7Data[ev][4] || "-").toString(), fromDate: fmtCairo_(eV7Data[ev][5], "yyyy-MM-dd"), toDate: fmtCairo_(eV7Data[ev][6], "yyyy-MM-dd"), reason: (eV7Data[ev][7] || "").toString(), status: (eV7Data[ev][8] || "Active").toString() });
      }
    }

    var extTickets = [];
    var extSheet = ss.getSheetByName("External_Tickets");
    if (extSheet && extSheet.getLastRow() > 1) {
      var eData = extSheet.getRange(2, 1, extSheet.getLastRow() - 1, Math.max(extSheet.getLastColumn(), 14)).getValues();
      for (var et = eData.length - 1; et >= 0; et--) {
        if (!eData[et][0]) continue;
        extTickets.push({ extId: eData[et][0].toString(), requesterName: (eData[et][2] || "").toString(), requesterEmail: (eData[et][3] || "").toString(), department: (eData[et][4] || "").toString(), title: (eData[et][5] || "").toString(), description: (eData[et][6] || "").toString(), priority: (eData[et][7] || "").toString(), slaHours: (eData[et][8] || "").toString(), assignedShifts: (eData[et][9] || "").toString(), status: (eData[et][11] || "").toString() });
      }
    }

    var canReviewKb = isManagementViewer || (currentUserObj && currentUserObj.permissions && currentUserObj.permissions.guidelines && (currentUserObj.permissions.guidelines.isDocOwner || currentUserObj.permissions.guidelines.edit));
    var kbList = [];
    var kbSheet = ss.getSheetByName("Knowledge_Guidelines");
    if (kbSheet && kbSheet.getLastRow() > 1) {
      var kData = kbSheet.getRange(2, 1, kbSheet.getLastRow() - 1, Math.max(kbSheet.getLastColumn(), 14)).getValues();
      for (var k = 0; k < kData.length; k++) {
        if (!kData[k][0]) continue;
        var revSt = (kData[k][7] || "Reviewed").toString().trim();
        if (!canReviewKb && revSt !== "Reviewed") continue;
        var histArr = []; try { histArr = JSON.parse((kData[k][6] || "[]").toString()); } catch (e) {}
        kbList.push({ articleId: kData[k][0].toString(), category: (kData[k][1] || "Fintech").toString(), title: (kData[k][2] || "").toString(), content: (kData[k][3] || "").toString(), updatedAt: fmtCairo_(kData[k][4], "MM/dd/yyyy hh:mm a"), updatedBy: (kData[k][5] || "").toString(), history: histArr, reviewStatus: revSt, itemType: (kData[k][9] || "SOP").toString(), country: (kData[k][10] || "Egypt").toString(), subCategory: (kData[k][11] || "General").toString(), templateText: (kData[k][12] || "-").toString(), stopReason: (kData[k][13] || "-").toString() });
      }
    }

    var docReqs = [];
    var docSheet = ss.getSheetByName("Doc_Requests");
    if (docSheet && docSheet.getLastRow() > 1) {
      var dData = docSheet.getRange(2, 1, docSheet.getLastRow() - 1, Math.max(docSheet.getLastColumn(), 14)).getValues();
      for (var dr = dData.length - 1; dr >= 0; dr--) {
        if (!dData[dr][0]) continue;
        docReqs.push({ docReqId: dData[dr][0].toString(), requesterName: (dData[dr][3] || "").toString(), targetGuideline: (dData[dr][5] || "").toString(), details: (dData[dr][6] || "").toString(), sla: (dData[dr][10] || "").toString(), status: (dData[dr][11] || "").toString() });
      }
    }

    var meetingsList = [];
    var mtgSheet = ss.getSheetByName("Team_Meetings");
    if (mtgSheet && mtgSheet.getLastRow() > 1) {
      var mtData = mtgSheet.getRange(2, 1, mtgSheet.getLastRow() - 1, 11).getValues();
      for (var mt = mtData.length - 1; mt >= 0; mt--) {
        if (!mtData[mt][0]) continue;
        var fbArr = []; try { fbArr = JSON.parse((mtData[mt][8] || "[]").toString()); } catch (e) {}
        meetingsList.push({ meetingId: mtData[mt][0].toString(), meetingType: (mtData[mt][1] || "Weekly Sync").toString(), title: (mtData[mt][2] || "").toString(), meetingDate: fmtCairo_(mtData[mt][3], "yyyy-MM-dd"), meetingTime: (mtData[mt][4] || "14:00").toString(), facilitator: (mtData[mt][5] || "").toString(), agenda: (mtData[mt][6] || "").toString(), status: (mtData[mt][7] || "Open for Feedback").toString(), feedbackList: fbArr, finalAgreedUpdates: (mtData[mt][9] || "").toString() });
      }
    }

    var coursesList = [];
    var crsSheet = ss.getSheetByName("Courses_Catalog");
    if (crsSheet && crsSheet.getLastRow() > 1) {
      var crData = crsSheet.getRange(2, 1, crsSheet.getLastRow() - 1, 10).getValues();
      for (var cr = 0; cr < crData.length; cr++) {
        if (!crData[cr][0]) continue;
        coursesList.push({ courseId: crData[cr][0].toString(), courseType: (crData[cr][1] || "").toString(), title: (crData[cr][2] || "").toString(), brief: (crData[cr][6] || "").toString() });
      }
    }

    var myCourseLogs = [];
    var clSheet = ss.getSheetByName("User_Course_Logs");
    if (clSheet && clSheet.getLastRow() > 1) {
      var clData = clSheet.getRange(2, 1, clSheet.getLastRow() - 1, Math.max(clSheet.getLastColumn(), 7)).getValues();
      for (var cl = 0; cl < clData.length; cl++) {
        if ((clData[cl][2] || "").toString().trim().toLowerCase() === uEmailLower) myCourseLogs.push({ courseId: (clData[cl][3] || "").toString(), shiftNum: clData[cl][4] });
      }
    }

    var requestsList = [];
    var reqSheet = ss.getSheetByName("Schedule_Requests");
    if (reqSheet && reqSheet.getLastRow() > 1) {
      var rData = reqSheet.getRange(2, 1, reqSheet.getLastRow() - 1, Math.max(reqSheet.getLastColumn(), 13)).getValues();
      for (var r = rData.length - 1; r >= 0; r--) {
        if (!rData[r][0]) continue;
        var fromDt = fmtCairo_(rData[r][5], "yyyy-MM-dd");
        var toDt = fmtCairo_(rData[r][6] || fromDt, "yyyy-MM-dd");
        var daysCnt = 1;
        try { var d1 = new Date(fromDt + "T00:00:00"), d2 = new Date(toDt + "T00:00:00"); if (!isNaN(d1.getTime()) && !isNaN(d2.getTime()) && d2 >= d1) daysCnt = Math.round((d2 - d1) / 86400000) + 1; } catch (e) {}
        requestsList.push({ requestId: rData[r][0].toString(), requesterEmail: (rData[r][2] || "").toString().toLowerCase(), requesterName: (rData[r][3] || "").toString(), requestType: (rData[r][4] || "").toString(), fromDate: fromDt, toDate: toDt, daysCount: daysCnt, reason: (rData[r][8] || "").toString(), workflowStatus: (rData[r][11] || "").toString() });
      }
    }

    var onboardingList = [];
    var onbSheet = ss.getSheetByName("Onboarding_Plan");
    if (onbSheet && onbSheet.getLastRow() > 1) {
      var oData = onbSheet.getRange(2, 1, onbSheet.getLastRow() - 1, 5).getValues();
      for (var o = 0; o < oData.length; o++) onboardingList.push({ day: oData[o][0], title: (oData[o][1] || "").toString(), topics: (oData[o][2] || "").toString() });
    }

    var concernsList = [];
    var conSheet = ss.getSheetByName("Audit_Concerns_Log");
    if (conSheet && conSheet.getLastRow() > 1) {
      var cData = conSheet.getRange(2, 1, conSheet.getLastRow() - 1, 16).getValues();
      for (var cn = cData.length - 1; cn >= 0; cn--) {
        if (!cData[cn][0]) continue;
        var engEm = (cData[cn][2] || "").toString().trim().toLowerCase();
        if (!isManagementViewer && engEm !== uEmailLower) continue;
        concernsList.push({
          concernId: cData[cn][0].toString(), meetingId: (cData[cn][1] || "").toString(),
          engineerEmail: engEm, engineerName: (cData[cn][3] || "").toString(),
          refId: (cData[cn][4] || "-").toString(), refType: (cData[cn][5] || "-").toString(),
          managerComment: (cData[cn][6] || "").toString(),
          meetingDate: fmtCairo_(cData[cn][7], "yyyy-MM-dd"),
          meetingTime: (cData[cn][8] || "").toString(), meetLink: (cData[cn][9] || "").toString(),
          engineerAckStatus: (cData[cn][11] || "Pending Engineer Approval").toString(),
          postMeetingVerdict: (cData[cn][12] || "Pending").toString(),
          managerFeedback: (cData[cn][13] || "-").toString()
        });
      }
    }

    var weeklyReportsList = [];
    var wkSheet = ss.getSheetByName("Weekly_Reports_Archive");
    if (wkSheet && wkSheet.getLastRow() > 1) {
      var wData = wkSheet.getRange(2, 1, wkSheet.getLastRow() - 1, 9).getValues();
      for (var wk = wData.length - 1; wk >= 0; wk--) {
        if (!wData[wk][0]) continue;
        weeklyReportsList.push({
          reportCode: wData[wk][0].toString(), year: parseInt(wData[wk][1], 10) || 2026, weekNum: parseInt(wData[wk][2], 10) || 1,
          periodLabel: (wData[wk][3] || "").toString(), summaryText: (wData[wk][4] || "").toString(),
          sentAt: fmtCairo_(wData[wk][7], "MM/dd/yyyy hh:mm a"),
          sentBy: (wData[wk][8] || "System").toString()
        });
      }
    }

    // 10. Notifications & Bell Counters
    var myNotifs = [];
    var totalNotifCount = 0, sinceShiftNotifCount = 0, unreadNotifCount = 0;
    var shiftStartMs = parseInt(props.getProperty("ACTIVE_SHIFT_START_MS") || "0", 10);
    var notifSheet = ss.getSheetByName("Notifications_Center");
    if (notifSheet && notifSheet.getLastRow() > 1) {
      var nCols = Math.max(notifSheet.getLastColumn(), 11);
      var nData = notifSheet.getRange(2, 1, notifSheet.getLastRow() - 1, nCols).getValues();
      for (var n = nData.length - 1; n >= 0; n--) {
        if ((nData[n][2] || "").toString().trim().toLowerCase() === uEmailLower) {
          totalNotifCount++;
          var nDate = nData[n][1] instanceof Date ? nData[n][1] : new Date(nData[n][1]);
          var nMs = !isNaN(nDate.getTime()) ? nDate.getTime() : 0;
          if (shiftStartMs > 0 && nMs >= shiftStartMs) sinceShiftNotifCount++;
          var isUnread = (nData[n][6] || "Read").toString() === "Unread";
          if (isUnread) unreadNotifCount++;

          if (myNotifs.length < 50) {
            myNotifs.push({
              notifId: nData[n][0].toString(),
              timestamp: !isNaN(nDate.getTime()) ? fmtCairo_(nDate, "MM/dd/yyyy hh:mm a") : (nData[n][1] || "").toString(),
              title: (nData[n][3] || "").toString(),
              message: (nData[n][4] || "").toString(),
              linkTab: (nData[n][5] || "tab-shifts").toString(),
              isRead: isUnread ? "Unread" : "Read",
              refId: (nData[n][7] || "-").toString()
            });
          }
        }
      }
    }

    var detectedShift = activeStatus === "ACTIVE" ? activeShift : ((hasPublishedSchedule && scheduledShiftForUser) ? scheduledShiftForUser : getAutoShift_());
    var isUserOnDuty = isSuperAdmin || (activeStatus === "ACTIVE" && (activeAgent.toLowerCase() === uEmailLower || activeAgent2.toLowerCase() === uEmailLower));

    var myActivePartialExit = null;
    var activeCoveringPartialExit = null;
    var approvedReadyToStartTemp = null;
    var pendingIncomingTempReq = null;
    var returnApprovalNeededForTemp = null;

    for (var px = 0; px < emergencyExitsList.length; px++) {
      var exItem = emergencyExitsList[px];
      if (exItem.status === "Pending Engineer Approval" && exItem.coverEmail === uEmailLower) {
        pendingIncomingTempReq = exItem;
      }
      if (exItem.status === "Approved - Ready to Start Temp" && exItem.coverEmail === uEmailLower) {
        approvedReadyToStartTemp = exItem;
      }
      if (exItem.status === "Approved & Active" && exItem.exitType === "Partial") {
        if (exItem.origEmail === uEmailLower) myActivePartialExit = exItem;
        if (exItem.coverEmail === uEmailLower) activeCoveringPartialExit = exItem;
      }
      if (exItem.status === "Return Requested - Awaiting Temp Approval" && exItem.coverEmail === uEmailLower) {
        returnApprovalNeededForTemp = exItem;
      }
    }

    // 11. Gamification Badges & Daily Shift Pulse Summary
    var userResolvedCount = tasksList.filter(function(t) {
      return (t.status === "Resolved" || t.status === "Closed") &&
             (t.assignedTo.toLowerCase().indexOf(uEmailLower) !== -1 || (t.timeline || []).some(function(x) { return (x.by || "").toLowerCase().indexOf(uEmailLower) !== -1; }));
    }).length;
    var userCleanHandovers = handoverReports.filter(function(h) {
      return (h.eng1Email === uEmailLower || h.eng2Email === uEmailLower) && h.signOffStatus === "Verified & Confirmed";
    }).length;
    var badgesList = [];
    if (userCleanHandovers >= 3) badgesList.push({ code: "ACCURATE_HO", label: "🎯 Zero-Mismatch Pro (" + userCleanHandovers + "x)" });
    if (userResolvedCount >= 10) badgesList.push({ code: "SPEED_RESOLVER", label: "⚡ Top Resolver (" + userResolvedCount + " Solved)" });

    var openForTargetShift = tasksList.filter(function(t) {
      return t.workType !== "RTN-Parent" && t.status !== "Resolved" && t.status !== "Closed" && t.status !== "Closed (Issued)" && t.status !== "Prepared" &&
             t.assignedTo.indexOf(detectedShift) !== -1;
    });
    var dailyShiftPulse = {
      shiftName: detectedShift,
      openTasksCount: openForTargetShift.length,
      carriedOverCount: openForTargetShift.filter(function(t) { return t.status.indexOf("Carried Over") !== -1; }).length,
      latestBriefId: handoverReports.length > 0 ? handoverReports[0].reportId : "None",
      latestBriefNote: handoverReports.length > 0 ? (handoverReports[0].fromShift + " ➔ " + handoverReports[0].toShift + " (" + handoverReports[0].stabilityStatus + ")") : "No recent brief"
    };

    return JSON.stringify({
      success: true,
      portalTitle: PORTAL_TITLE_V83,
      serverNowMs: now.getTime(),
      todayStr: todayStr,
      cairoNowDisplay: cairoNowDisplay,
      hasPublishedSchedule: hasPublishedSchedule,
      scheduleOwner: scheduleOwner,
      docOwner: docOwner,
      managerUser: managerUser,
      badges: badgesList,
      dailyShiftPulse: dailyShiftPulse,
      shiftState: {
        status: activeStatus, agent: activeAgent, agent2: activeAgent2, isUserOnDuty: isUserOnDuty,
        isDualShift: hasPublishedSchedule && activeAgent2 !== "",
        myEngineerNum: activeAgent.toLowerCase() === uEmailLower ? 1 : (activeAgent2.toLowerCase() === uEmailLower ? 2 : (hasPublishedSchedule ? scheduledRoleNum : 1)),
        scheduledShiftToday: hasPublishedSchedule ? scheduledShiftForUser : "",
        shift: activeShift, shiftId: activeShiftId,
        startMs: startMsNum, endTimeStr: endFormatted, endMs: endMsNum,
        autoDetectedShift: detectedShift, nextShiftAuto: getNextShiftName_(detectedShift), nextShiftReady: nextReady,
        nextShiftReadyBy: nextReadyBy, nextShiftReadyEmail: nextReadyEmail, nextShiftReadyAt: nextReadyAt,
        tempChainCount: tempChainCount, delayedPrimary: delayedPrimary,
        isTempShiftActive: activeShiftId.indexOf("-TMP") !== -1,
        eng1BriefDraft: draftBriefObj, hoSubmittedAwaitingEnd: hoSubmittedReady,
        myActivePartialExit: myActivePartialExit,
        activeCoveringPartialExit: activeCoveringPartialExit,
        approvedReadyToStartTemp: approvedReadyToStartTemp,
        pendingIncomingTempReq: pendingIncomingTempReq,
        returnApprovalNeededForTemp: returnApprovalNeededForTemp
      },
      team: teamList,
      operationalTeam: operationalTeam,
      ownerships: ownershipsList,
      rulesV7: rulesListV7,
      exceptionsV7: exceptionsListV7,
      providers: providersList,
      brands: brandsList,
      channels: channelsList,
      handoverReports: handoverReports,
      tasks: tasksList.reverse(),
      personalAlerts: myPersonalAlerts,
      overtimes: overtimesList,
      overtimeCycle: otCycle,
      delays: delaysList,
      emergencyExits: emergencyExitsList,
      historyShifts: historyShiftsList,
      splitShifts: splitShiftsList,
      extTickets: extTickets,
      guidelines: kbList,
      docRequests: docReqs,
      meetings: meetingsList,
      courses: coursesList,
      myCourseLogs: myCourseLogs,
      schedule: scheduleList,
      requests: requestsList,
      onboarding: onboardingList,
      concerns: concernsList,
      weeklyReports: weeklyReportsList,
      isSuperAdmin: isSuperAdmin,
      isManagementViewer: isManagementViewer,
      canViewNotifAudit: canViewNotifAudit,
      notifications: myNotifs,
      notifStats: { total: totalNotifCount, sinceShift: sinceShiftNotifCount, unread: unreadNotifCount }
    });
  } catch (err) {
    return JSON.stringify({ success: false, error: err.toString() });
  }
}

function computeOvertimePayrollCycle_(overtimesList, now) {
  var y = parseInt(fmtCairo_(now, "yyyy"), 10);
  var m = parseInt(fmtCairo_(now, "M"), 10) - 1;
  var d = parseInt(fmtCairo_(now, "d"), 10);
  var cycleStart = d >= 21 ? new Date(y, m, 21) : new Date(y, m - 1, 21);
  var cycleEnd = d >= 21 ? new Date(y, m + 1, 20) : new Date(y, m, 20);
  var startStr = fmtCairo_(cycleStart, "yyyy-MM-dd");
  var endStr = fmtCairo_(cycleEnd, "yyyy-MM-dd");

  var validRecords = overtimesList.filter(function(o) {
    return o.date >= startStr && o.date <= endStr && o.auditVerdict === "Valid";
  });
  return {
    startStr: startStr,
    endStr: endStr,
    isReviewDay17: (d === 17),
    validRecords: validRecords
  };
}

// =============================================================================
// 4. ULTRA-FAST SHIFT LIFECYCLE & HND SPAWN UPON INCOMING 'START SHIFT'
// =============================================================================
function spawnPendingHandoverTasksUponStartShift_(ss, props, now, shiftType, actorLabel) {
  var pendingRepId = props.getProperty("PENDING_HND_FOR_REP") || "";
  var pendingJson = props.getProperty("PENDING_HND_PAYLOAD_JSON") || "";
  if (!pendingRepId || !pendingJson) return [];

  var tasksSheet = ss.getSheetByName("Tasks_Board");
  if (!tasksSheet) return [];

  if (tasksSheet.getLastRow() > 1) {
    var existingRefs = tasksSheet.getRange(2, 1, tasksSheet.getLastRow() - 1, 3).getValues();
    for (var k = 0; k < existingRefs.length; k++) {
      if ((existingRefs[k][0] || "").toString().indexOf("HND-") === 0 && (existingRefs[k][2] || "").toString().trim() === pendingRepId) {
        props.deleteProperty("PENDING_HND_FOR_REP");
        props.deleteProperty("PENDING_HND_PAYLOAD_JSON");
        return [];
      }
    }
  }

  var metaObj = {};
  try { metaObj = JSON.parse(pendingJson); } catch (e) {}
  var nowStr = fmtCairo_(now, "MM/dd/yyyy hh:mm a");
  var fromShift = metaObj.fromShift || "Previous Shift";
  var fromAgent = metaObj.fromAgent || "System";
  var items = metaObj.items || [];
  var createdList = [];

  items.forEach(function(item) {
    if (item.count > 0 && (item.reason === "Workload" || item.reason === "Checked")) {
      var hndId = getNextTaskIdByPrefix_(tasksSheet, "HND");
      var desc = "[" + pendingRepId + " | " + item.label + "] " + item.count + " pending ticket(s) handed over from " + fromShift + " [Reason: " + item.reason + "]";
      var tl = [{ at: nowStr, by: "System", creatorEmail: "system", shift: shiftType, action: "Auto-Created [HND] on Start Shift (" + pendingRepId + ")", note: desc }];
      tasksSheet.appendRow([
        hndId, now, pendingRepId, item.label, desc, fromShift + " (" + fromAgent + ")", shiftType,
        "High", "Review & handle pending handed-over tickets", "", "Handover (" + item.reason + ")",
        "Pending", 0, "HND", "system", JSON.stringify(tl), item.country || "Egypt", "{}", "{}", "[]", "-", "-", pendingRepId, item.count, "System"
      ]);
      createdList.push(hndId);
    }
  });

  props.deleteProperty("PENDING_HND_FOR_REP");
  props.deleteProperty("PENDING_HND_PAYLOAD_JSON");

  if (createdList.length > 0) {
    pushNotificationAndEmail_("ALL_TEAM", "📋 Handover Tasks Activated (" + createdList.join(", ") + ")",
      "Starting (" + shiftType + ") shift activated " + createdList.length + " HND task(s) from " + pendingRepId + ".", "tab-work", false, createdList[0], "Handover_Brief");
  }
  return createdList;
}

function webSignalReadyToReceive(userEmail, userName, delegateActorEmail) {
  var props = PropertiesService.getScriptProperties();
  if (props.getProperty("ACTIVE_STATUS") !== "ACTIVE") {
    return { success: false, message: "ℹ️ Previous shift already ended! Click '▶ Start Shift' directly to begin." };
  }
  var uLower = userEmail.toLowerCase();
  var ag1 = props.getProperty("ACTIVE_AGENT") || "";
  var ag2 = props.getProperty("ACTIVE_AGENT_2") || "";
  if (ag1.toLowerCase() === uLower || ag2.toLowerCase() === uLower) {
    return { success: false, message: "⚠️ You are already active on the current shift." };
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var now = new Date();
  var todayStr = fmtCairo_(now, "yyyy-MM-dd");

  var savedEndMs = parseInt(props.getProperty("SHIFT_END_MS") || "0", 10);
  var inLast10Mins = savedEndMs > 0 && now.getTime() >= (savedEndMs - 10 * 60 * 1000);
  var hasApprovedCover = false;

  if (!inLast10Mins) {
    var exSheet = ss.getSheetByName("Emergency_Exits_Log");
    if (exSheet && exSheet.getLastRow() > 1) {
      var exData = exSheet.getRange(2, 12, exSheet.getLastRow() - 1, 4).getValues();
      for (var i = 0; i < exData.length; i++) {
        var stEx = (exData[i][3] || "").toString().trim();
        if ((exData[i][0] || "").toString().trim().toLowerCase() === uLower && (stEx === "Approved & Active" || stEx === "Approved - Ready to Start Temp")) {
          hasApprovedCover = true;
          break;
        }
      }
    }
    if (!hasApprovedCover) {
      var spSheet = ss.getSheetByName("Split_Shifts_Schedule");
      if (spSheet && spSheet.getLastRow() > 1) {
        var spData = spSheet.getRange(2, 3, spSheet.getLastRow() - 1, 18).getValues();
        for (var j = 0; j < spData.length; j++) {
          var sDt = fmtCairo_(spData[j][0], "yyyy-MM-dd");
          var ovSt = (spData[j][13] || "").toString();
          if (sDt === todayStr && ovSt.indexOf("Approved") !== -1) {
            var t1 = (spData[j][5] || "").toString().toLowerCase();
            var t2 = (spData[j][9] || "").toString().toLowerCase();
            var t3 = (spData[j][14] || "").toString().toLowerCase();
            if (t1 === uLower || t2 === uLower || t3 === uLower) { hasApprovedCover = true; break; }
          }
        }
      }
    }
  }

  if (!inLast10Mins && !hasApprovedCover) {
    return { success: false, message: "⏰ 'Ready to Receive' only unlocks during the last 10 minutes of the active shift (or after approving an Emergency/Cover request)." };
  }

  var actorLabel = formatActorBadge_(userName, userEmail, delegateActorEmail);
  var nowStr = fmtCairo_(now, "MM/dd/yyyy hh:mm a");

  props.setProperties({
    "NEXT_SHIFT_READY": "true",
    "NEXT_SHIFT_READY_BY": actorLabel,
    "NEXT_SHIFT_READY_EMAIL": uLower,
    "NEXT_SHIFT_READY_AT": nowStr
  });

  var targets = [ag1];
  if (ag2) targets.push(ag2);
  pushNotificationAndEmail_(targets, "✋ Incoming Engineer Ready to Receive!",
    actorLabel + " signaled readiness to receive the shift at " + nowStr + " (Cairo). You can now submit your Handover & close the shift.", "tab-shifts", true, "-", "Shift_Coverage");

  safeWriteMasterLog_("Shift_Lifecycle", "Ready to Receive", "Success", actorLabel + " signaled Ready", props.getProperty("ACTIVE_SHIFT_ID"), "Ready = True", "-", delegateActorEmail || "-", "Normal", "Shift_Lifecycle");
  return { success: true, message: "✅ Readiness signal sent & next shift reserved for " + userName + "!" };
}

function webShiftCheckIn(userEmail, userName, delegateActorEmail) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var props = PropertiesService.getScriptProperties();
    var uLower = userEmail.toLowerCase();
    var actorLabel = formatActorBadge_(userName, userEmail, delegateActorEmail);

    var reservedReadyEmail = (props.getProperty("NEXT_SHIFT_READY_EMAIL") || "").toLowerCase();
    if (reservedReadyEmail && reservedReadyEmail !== uLower) {
      return { success: false, message: "⛔ Shift Reserved: (" + reservedReadyEmail + ") pressed 'Ready to Receive' and is assigned to start this shift." };
    }

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var now = new Date();
    var todayStr = fmtCairo_(now, "yyyy-MM-dd");
    var autoShift = getAutoShift_();

    var hasPublishedSchedule = false, schedShift = "", schedRoleNum = 0;
    var schedSheet = ss.getSheetByName("Shift_Schedule");
    if (schedSheet && schedSheet.getLastRow() > 1) {
      var sData = schedSheet.getRange(2, 1, schedSheet.getLastRow() - 1, 9).getValues();
      for (var s = 0; s < sData.length; s++) {
        var pub = (sData[s][8] || "Published").toString().trim();
        if (pub === "Published") hasPublishedSchedule = true;
        var dVal = fmtCairo_(sData[s][0], "yyyy-MM-dd");
        if (dVal === todayStr && pub === "Published") {
          var e1 = (sData[s][3] || "").toString().toLowerCase();
          var e2 = (sData[s][4] || "").toString().toLowerCase();
          if (e1.indexOf(uLower) !== -1) { schedShift = (sData[s][2] || "").toString().trim(); schedRoleNum = 1; }
          else if (e2.indexOf(uLower) !== -1) { schedShift = (sData[s][2] || "").toString().trim(); schedRoleNum = 2; }
        }
      }
    }

    if (hasPublishedSchedule && schedShift !== autoShift) {
      var hasApprovedCover = false;
      var exSheet = ss.getSheetByName("Emergency_Exits_Log");
      if (exSheet && exSheet.getLastRow() > 1) {
        var exData = exSheet.getRange(2, 12, exSheet.getLastRow() - 1, 4).getValues();
        for (var i = 0; i < exData.length; i++) {
          var stEx = (exData[i][3] || "").toString().trim();
          if ((exData[i][0] || "").toString().trim().toLowerCase() === uLower && (stEx === "Approved & Active" || stEx === "Approved - Ready to Start Temp")) {
            hasApprovedCover = true; break;
          }
        }
      }
      if (!hasApprovedCover) {
        return {
          success: false,
          message: schedShift
            ? ("⛔ Shift Access Denied: According to the schedule, your shift today is (" + schedShift + "), not (" + autoShift + ").")
            : ("⛔ Off / Unscheduled Today: You are not scheduled for (" + autoShift + ") today and have no approved coverage request.")
        };
      }
    }

    var shiftType = (hasPublishedSchedule && schedShift) ? schedShift : autoShift;
    var historySheet = ss.getSheetByName("Shifts_History");
    if (!historySheet) {
      historySheet = ss.insertSheet("Shifts_History");
      historySheet.appendRow(["Timestamp", "Shift ID", "Engineer", "Shift", "Action", "Outcome", "Status", "Notes"]);
    }

    if (props.getProperty("ACTIVE_STATUS") === "ACTIVE") {
      var curId = props.getProperty("ACTIVE_SHIFT_ID") || "";
      var ag1 = (props.getProperty("ACTIVE_AGENT") || "").toLowerCase();
      var ag2 = (props.getProperty("ACTIVE_AGENT_2") || "").toLowerCase();
      var curShift = props.getProperty("ACTIVE_SHIFT");

      if (curId.indexOf("-TMP") !== -1) {
        return { success: false, message: "⚠️ Temporary Engineer (" + ag1 + ") is covering your shift (" + curId + "). Click 'Continue Shift' or 'Request Handover' first." };
      }
      if (hasPublishedSchedule && curShift === shiftType && ag1 !== uLower && ag2 === "" && schedRoleNum === 2) {
        props.setProperty("ACTIVE_AGENT_2", userEmail);
        historySheet.appendRow([now, curId, actorLabel, shiftType, "Check In (Engineer 2)", "Joined Dual Shift", "Active", "Partner: " + ag1]);
        return { success: true, message: "✅ Welcome Engineer 2! You joined (" + shiftType + " | ID: " + curId + ")." };
      }
      return { success: false, message: "⚠️ Shift Already Active (" + ag1 + (ag2 ? " & " + ag2 : "") + " - " + curShift + ")." };
    }

    var shiftEndTime = calculateShiftEndTime_(now, shiftType);
    var shiftId = getNextCodeStartingAt1_(historySheet, 2, "SHF");

    historySheet.appendRow([now, shiftId, actorLabel, shiftType, "Check In (Solo / Primary)", "Shift Started", "Active", ""]);

    props.setProperties({
      "ACTIVE_STATUS": "ACTIVE",
      "ACTIVE_AGENT": userEmail,
      "ACTIVE_AGENT_2": "",
      "ACTIVE_SHIFT": shiftType,
      "ACTIVE_SHIFT_ID": shiftId,
      "ACTIVE_SHIFT_START_MS": now.getTime().toString(),
      "SHIFT_END_MS": shiftEndTime.getTime().toString(),
      "ORIGINAL_SHIFT_END_MS": shiftEndTime.getTime().toString(),
      "ACTIVE_DELAY_ID": "",
      "NEXT_SHIFT_READY": "false",
      "NEXT_SHIFT_READY_BY": "",
      "NEXT_SHIFT_READY_EMAIL": "",
      "NEXT_SHIFT_READY_AT": "",
      "TEMP_CHAIN_COUNT": "0",
      "PRIMARY_DELAYED_AGENT": "",
      "ENG1_BRIEF_DRAFT_JSON": "",
      "HO_SUBMITTED_AWAITING_END": "false"
    });

    var spawnedHnd = spawnPendingHandoverTasksUponStartShift_(ss, props, now, shiftType, actorLabel);
    var hndMsg = spawnedHnd.length > 0 ? (" | Activated Handover Tasks: " + spawnedHnd.join(", ")) : "";

    safeWriteMasterLog_("Shift_Lifecycle", "Shift Started", "Success", "Started shift (" + shiftType + ") by " + actorLabel + hndMsg, shiftId, "Offline ➔ Active", "-", delegateActorEmail || "-", "Normal", "Shift_Lifecycle");
    var formattedEnd = fmtCairo_(shiftEndTime, "hh:mm a");
    return { success: true, message: "✅ Shift Started (" + shiftType + " | ID: " + shiftId + ") | Ends at " + formattedEnd + " (Cairo)" + hndMsg };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

function webPreCheckEndShift(userEmail) {
  var lockErr = assertUserOnActiveShift_(userEmail);
  if (lockErr) return { success: false, message: lockErr };

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var tasksSheet = ss.getSheetByName("Tasks_Board");
  var props = PropertiesService.getScriptProperties();
  var activeShift = props.getProperty("ACTIVE_SHIFT");
  var now = new Date();

  var openTasks = [];
  if (tasksSheet && tasksSheet.getLastRow() > 1) {
    var tData = tasksSheet.getRange(2, 1, tasksSheet.getLastRow() - 1, Math.max(tasksSheet.getLastColumn(), 14)).getValues();
    for (var i = 0; i < tData.length; i++) {
      var tId = (tData[i][0] || "").toString().trim();
      var assigned = (tData[i][6] || "").toString().trim();
      var status = (tData[i][11] || "").toString().trim();
      var wType = (tData[i][13] || "").toString().trim();
      if (tId !== "" && wType !== "RTN-Parent" && status !== "Resolved" && status !== "Closed" && status !== "Closed (Issued)" && status !== "Prepared" && status.indexOf("Stopped") !== 0 && status !== "Carry Over" && assigned.indexOf(activeShift) !== -1) {
        openTasks.push(tId + " [" + status + "]");
      }
    }
  }
  if (openTasks.length > 0) {
    return {
      success: false,
      message: "⛔ Open Tasks Must Be Handled First!\n\nUnhandled tasks on (" + activeShift + "):\n• " + openTasks.join("\n• ") + "\n\nUpdate them to 'Resolved' or 'Carry Over' first."
    };
  }

  var savedEndMs = props.getProperty("SHIFT_END_MS");
  var shiftEndTime = savedEndMs ? new Date(parseInt(savedEndMs, 10)) : calculateShiftEndTime_(now, activeShift);
  var briefOpenTime = new Date(shiftEndTime.getTime() - (10 * 60 * 1000));
  var endStr = fmtCairo_(shiftEndTime, "hh:mm a");

  if (now < briefOpenTime) {
    return { success: false, message: "⏰ Brief Window Not Open Yet! Your (" + activeShift + ") shift ends at " + endStr + ". Handover unlocks in the last 10 minutes." };
  }
  return { success: true, shiftEndTimeMs: shiftEndTime.getTime(), endStr: endStr };
}

function webSubmitHandoverAndEndShift(payload, userEmail, userName, delegateActorEmail) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var props = PropertiesService.getScriptProperties();
    if (props.getProperty("ACTIVE_STATUS") !== "ACTIVE") {
      return { success: true, closedNow: true, message: "✅ Shift is already closed." };
    }

    var preCheck = webPreCheckEndShift(userEmail);
    if (!preCheck.success) return preCheck;

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var now = new Date();
    var actorLabel = formatActorBadge_(userName, userEmail, delegateActorEmail);

    var ag1 = props.getProperty("ACTIVE_AGENT") || "";
    var ag2 = props.getProperty("ACTIVE_AGENT_2") || "";
    var isDual = ag2 !== "";

    if (isDual && ag1.toLowerCase() === userEmail.toLowerCase() && !payload.isEng2Confirmed) {
      payload.submittedByEng1 = actorLabel;
      props.setProperty("ENG1_BRIEF_DRAFT_JSON", JSON.stringify(payload));
      pushNotificationAndEmail_(ag2, "📋 Engineer 1 Submitted Handover Brief — Please Confirm",
        actorLabel + " prepared the Handover Brief. Review/edit and click 'Confirm & End Shift'.", "tab-shifts", true, "-", "Handover_Brief");
      return { success: true, message: "✅ Brief saved! Waiting for Engineer 2 (" + ag2 + ") to confirm and close the shift." };
    }

    if (props.getProperty("NEXT_SHIFT_READY") !== "true") {
      return { success: false, message: "✋ Cannot submit handover until the incoming engineer presses 'Ready to Receive'." };
    }

    var shiftEndTime = new Date(preCheck.shiftEndTimeMs);
    var origEndMsStr = props.getProperty("ORIGINAL_SHIFT_END_MS");
    var baselineEndTime = origEndMsStr ? new Date(parseInt(origEndMsStr, 10)) : shiftEndTime;
    var minLogoutTime = new Date(shiftEndTime.getTime() + (1 * 60 * 1000));

    if (now < minLogoutTime && !payload.forceAutoCloseNow) {
      payload.submittedBy = actorLabel;
      props.setProperty("ENG1_BRIEF_DRAFT_JSON", JSON.stringify(payload));
      props.setProperty("HO_SUBMITTED_AWAITING_END", "true");
      var waitSecs = Math.ceil((minLogoutTime.getTime() - now.getTime()) / 1000);
      return {
        success: true,
        scheduledAutoClose: true,
        closeAtMs: minLogoutTime.getTime(),
        message: "✅ Handover Form Saved! Your shift will automatically close 1 minute after official end (" + fmtCairo_(minLogoutTime, "hh:mm:ss a") + " — in " + waitSecs + "s)."
      };
    }

    var hoSheet = ss.getSheetByName("Shift_Handover_Reports");
    if (!hoSheet) {
      hoSheet = ss.insertSheet("Shift_Handover_Reports");
      hoSheet.appendRow(["Report ID", "Timestamp", "From Shift", "From Engineer", "To Shift", "MaxAnother", "MaxOur", "JiraNew", "JiraAssigned", "WhatsAppJSON", "SlackJSON", "Stability", "StabilityJSON", "SignOff", "ReceivedBy", "ReceiverComment", "ManagerMentioned", "JiraFinAck", "JiraFinOpen", "CountersReasons", "BriefChecklist", "Eng1Email", "Eng2Email", "Eng2Status", "Mismatch Verdict", "Mismatch Reviewed By", "Mismatch Screenshot"]);
    }
    var tasksSheet = ss.getSheetByName("Tasks_Board");
    var historySheet = ss.getSheetByName("Shifts_History");
    var otSheet = ss.getSheetByName("Overtimes_Log");
    var delaySheet = ss.getSheetByName("Delayed_Ready_Log");

    var activeShift = props.getProperty("ACTIVE_SHIFT");
    var shiftId = props.getProperty("ACTIVE_SHIFT_ID");
    var toShift = getNextShiftName_(activeShift);
    var delayedPrimary = props.getProperty("PRIMARY_DELAYED_AGENT") || "-";
    var activeDelayId = props.getProperty("ACTIVE_DELAY_ID") || "";
    var incomingReadyEmail = props.getProperty("NEXT_SHIFT_READY_EMAIL") || "";

    var otMinutes = Math.floor((now.getTime() - baselineEndTime.getTime()) / (60 * 1000));
    var otMsg = "";
    if (otMinutes >= 5 && otSheet) {
      var otId = getNextCodeStartingAt1_(otSheet, 1, "OT");
      otSheet.appendRow([
        otId, fmtCairo_(now, "yyyy-MM-dd"), ag1, actorLabel, shiftId,
        activeShift, fmtCairo_(baselineEndTime, "hh:mm a"),
        props.getProperty("NEXT_SHIFT_READY_AT") || "-", fmtCairo_(now, "hh:mm a"),
        otMinutes, "Delayed Handover / Ready by: " + (props.getProperty("NEXT_SHIFT_READY_BY") || "-"),
        delayedPrimary, delayedPrimary, "Pending Review", "-"
      ]);
      otMsg = " | ⏱️ Overtime Recorded: +" + otMinutes + " mins (" + otId + ")";
      pushNotificationAndEmail_("MANAGEMENT", "⏱️ New Overtime Audit Required (" + otId + ")",
        actorLabel + " logged +" + otMinutes + " mins overtime on shift " + shiftId + ". Review in Management Hub.", "tab-management", false, otId, "Management_Audit");
    }

    if (activeDelayId && delaySheet && delaySheet.getLastRow() > 1) {
      var dlRows = delaySheet.getRange(2, 1, delaySheet.getLastRow() - 1, 9).getValues();
      for (var dIdx = 0; dIdx < dlRows.length; dIdx++) {
        if ((dlRows[dIdx][0] || "").toString().trim() === activeDelayId) {
          delaySheet.getRange(dIdx + 2, 8).setValue(Math.max(15, otMinutes));
          delaySheet.getRange(dIdx + 2, 9).setValue("Extended Overtime Coverage (Total Delay: +" + Math.max(15, otMinutes) + "m | OT: " + otMsg + ")");
          break;
        }
      }
    }

    var carryCount = 0;
    if (tasksSheet && tasksSheet.getLastRow() > 1) {
      var tData = tasksSheet.getRange(2, 1, tasksSheet.getLastRow() - 1, Math.max(tasksSheet.getLastColumn(), 16)).getValues();
      for (var i = 0; i < tData.length; i++) {
        if (tData[i][0] && (tData[i][11] || "").toString().trim() === "Carry Over") {
          var r = i + 2;
          var newAsgTrail = appendAssigneeArrowTrail_(tData[i][6], toShift, tData[i][11]);
          tasksSheet.getRange(r, 7).setValue(newAsgTrail);
          tasksSheet.getRange(r, 12).setValue("Carried Over - Pending");
          carryCount++;
        }
      }
    }

    var repId = getNextCodeStartingAt1_(hoSheet, 1, "REP");
    var reasons = payload.countersReasons || {};
    var fromAgentsLabel = isDual ? (ag1 + " & " + ag2) : actorLabel;

    var hndCandidates = [
      { count: parseInt(payload.maxAnother, 10) || 0, reason: reasons.maxAnother || "", label: "MaxSupport EG — Another", country: "Egypt" },
      { count: parseInt(payload.jiraNew, 10) || 0, reason: reasons.jiraNew || "", label: "Jira Morocco — Pending", country: "Morocco" },
      { count: parseInt(payload.jiraFintechOpen, 10) || 0, reason: reasons.jiraFintechOpen || "", label: "Jira Fintech — Open", country: "Egypt" }
    ];
    var validHndItems = hndCandidates.filter(function(item) {
      return item.count > 0 && (item.reason === "Workload" || item.reason === "Checked");
    });

    hoSheet.appendRow([
      repId, now, activeShift, fromAgentsLabel, toShift,
      payload.maxAnother || 0, payload.maxOur || 0, payload.jiraNew || 0, payload.jiraAssigned || 0,
      JSON.stringify(payload.whatsappItems || []), JSON.stringify(payload.slackItems || []),
      payload.stabilityStatus || "All Services Stable (Egypt & Morocco)", JSON.stringify(payload.stabilityDetails || {}),
      "Pending Receiver Review", "-", "-", "No", payload.jiraFintechAck || 0, payload.jiraFintechOpen || 0,
      JSON.stringify(reasons), "[]", ag1.toLowerCase(), ag2 ? ag2.toLowerCase() : "-", isDual ? "Confirmed by Eng 2" : "Solo Shift",
      "N/A", "-", "-"
    ]);

    var summary = "Handover " + repId + " -> " + toShift + " (CarryOver: " + carryCount + ", Queued HND: " + validHndItems.length + ")" + otMsg;
    historySheet.appendRow([now, shiftId, fromAgentsLabel, activeShift, "Check Out", "Shift Ended with Handover", "Closed", summary]);

    pushNotificationAndEmail_(ag1, "✅ Handover Form Submitted Successfully (" + repId + ")",
      "Your handover brief (" + repId + ") for (" + activeShift + ") shift was submitted successfully and your shift is closed.", "tab-shifts", false, repId, "Handover_Brief");

    if (incomingReadyEmail) {
      pushNotificationAndEmail_(incomingReadyEmail, "🚀 Previous Shift Ended — Click 'Start Shift' Now!",
        actorLabel + " submitted Handover (" + repId + ") and closed the (" + activeShift + ") shift. Click '▶ Start Shift' now to begin (" + toShift + ") and receive your Handover Brief & HND tasks.", "tab-shifts", true, repId, "Shift_Coverage");
    }

    props.setProperties({
      "ACTIVE_STATUS": "LOGGED_OUT",
      "ACTIVE_AGENT": "",
      "ACTIVE_AGENT_2": "",
      "ACTIVE_SHIFT": "",
      "ACTIVE_SHIFT_ID": "-",
      "ACTIVE_SHIFT_START_MS": "",
      "SHIFT_END_MS": "",
      "ORIGINAL_SHIFT_END_MS": "",
      "ACTIVE_DELAY_ID": "",
      "NEXT_SHIFT_READY": "false",
      "NEXT_SHIFT_READY_BY": "",
      "NEXT_SHIFT_READY_AT": "",
      "TEMP_CHAIN_COUNT": "0",
      "PRIMARY_DELAYED_AGENT": "",
      "ENG1_BRIEF_DRAFT_JSON": "",
      "HO_SUBMITTED_AWAITING_END": "false",
      "PENDING_HND_FOR_REP": validHndItems.length > 0 ? repId : "",
      "PENDING_HND_PAYLOAD_JSON": validHndItems.length > 0 ? JSON.stringify({ fromShift: activeShift, fromAgent: fromAgentsLabel, items: validHndItems }) : ""
    });

    safeWriteMasterLog_("Shift_Handover", "Handover & Shift Ended", "Success", repId + " submitted & shift closed by " + actorLabel + otMsg, repId, activeShift + " ➔ Closed", summary, delegateActorEmail || "-", "Normal", "Shift_Handover");
    return {
      success: true,
      closedNow: true,
      message: "✅ Structured Handover (" + repId + ") submitted & shift officially ENDED!" + otMsg
    };
  } catch (err) {
    return { success: false, message: "❌ Error during handover: " + err.toString() };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

function webFinalizeScheduledShiftClose(userEmail, userName, delegateActorEmail) {
  var props = PropertiesService.getScriptProperties();
  if (props.getProperty("ACTIVE_STATUS") !== "ACTIVE") {
    return { success: true, closedNow: true, message: "✅ Shift closed." };
  }
  var draftJson = props.getProperty("ENG1_BRIEF_DRAFT_JSON");
  var payload = {};
  try { if (draftJson) payload = JSON.parse(draftJson); } catch (e) {}
  payload.forceAutoCloseNow = true;
  return webSubmitHandoverAndEndShift(payload, userEmail, userName, delegateActorEmail);
}

function webConfirmIncomingBriefReview(reportId, checklistResults, hasMismatch, userEmail, userName, delegateActorEmail) {
  var lockErr = assertUserOnActiveShift_(userEmail);
  if (lockErr) return { success: false, message: lockErr };

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var hoSheet = ss.getSheetByName("Shift_Handover_Reports");
  var actorLabel = formatActorBadge_(userName, userEmail, delegateActorEmail);
  var data = hoSheet.getRange(2, 1, hoSheet.getLastRow() - 1, Math.max(hoSheet.getLastColumn(), 27)).getValues();

  for (var i = 0; i < data.length; i++) {
    if (data[i][0].toString() === reportId) {
      var r = i + 2;
      var eng1Em = (data[i][21] || "").toString().trim().toLowerCase();
      var eng2Em = (data[i][22] || "").toString().trim().toLowerCase();
      var statusLabel = hasMismatch ? "Reviewed with Mismatch Flagged" : "Verified & Confirmed";
      var mismatchItems = checklistResults.filter(function(c) { return !c.verified; });
      var mismatchSummary = mismatchItems
        .map(function(c) { return c.label + " (Expected: " + c.expected + (c.actualCount ? ", Actual: " + c.actualCount : "") + " — Note: " + (c.comment || "-") + ")"; })
        .join(" | ");
      var screenshots = mismatchItems.map(function(c) { return c.screenshot || ""; }).filter(function(s) { return s !== ""; }).join(" | ");

      hoSheet.getRange(r, 14, 1, 3).setValues([[statusLabel, actorLabel, mismatchSummary || "All Verified"]]);
      hoSheet.getRange(r, 21).setValue(JSON.stringify(checklistResults));
      hoSheet.getRange(r, 25, 1, 3).setValues([[hasMismatch ? "Pending Review" : "N/A", "-", screenshots || "-"]]);

      var prevOwners = [eng1Em];
      if (eng2Em && eng2Em !== "-") prevOwners.push(eng2Em);
      pushNotificationAndEmail_(prevOwners, (hasMismatch ? "⚠️ Handover Brief Reviewed with Mismatch (" : "✅ Handover Brief Verified by Receiver (") + reportId + ")",
        actorLabel + " reviewed your handover report (" + reportId + "): " + (mismatchSummary || "All items verified & confirmed."), "tab-shifts", false, reportId, "Handover_Brief");

      if (hasMismatch) {
        hoSheet.getRange(r, 17).setValue("Yes (Manager Notified)");
        pushNotificationAndEmail_("MANAGEMENT", "⚠️ Handover Brief Mismatch Flagged (" + reportId + ")",
          actorLabel + " reported a mismatch while receiving shift brief (" + reportId + "):\n\n" + mismatchSummary, "tab-management", true, reportId, "Management_Audit");
      }

      safeWriteMasterLog_("Shift_Handover", "Incoming Brief Verified", "Success", reportId + " -> " + statusLabel + " by " + actorLabel, reportId, statusLabel, mismatchSummary || "Verified", delegateActorEmail || "-", "Normal", "Shift_Handover");
      return {
        success: true,
        message: hasMismatch
          ? "⚠️ Brief verified with Mismatch flagged & Manager notified in Management Hub!"
          : "✅ Incoming Brief verified & confirmed!"
      };
    }
  }
  return { success: false, message: "Not found." };
}

function webReviewHandoverMismatch(reportId, verdict, comment, managerEmail, managerName) {
  if (!comment || !comment.trim()) return { success: false, message: "⚠️ Mandatory comment required." };
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var hoSheet = ss.getSheetByName("Shift_Handover_Reports");
  var nowStr = fmtCairo_(new Date(), "MM/dd/yyyy hh:mm a");
  var cleanVerdict = (verdict === "Valid") ? "Valid" : "Invalid";

  var data = hoSheet.getRange(2, 1, hoSheet.getLastRow() - 1, Math.max(hoSheet.getLastColumn(), 27)).getValues();
  for (var i = 0; i < data.length; i++) {
    if (data[i][0].toString().trim() === reportId) {
      var r = i + 2;
      hoSheet.getRange(r, 25, 1, 2).setValues([[cleanVerdict, managerName + " (" + nowStr + "): " + comment]]);
      var eng1Em = (data[i][21] || "").toString().trim().toLowerCase();
      if (eng1Em) {
        pushNotificationAndEmail_(eng1Em, "⚖️ Manager Mismatch Decision (" + reportId + ")",
          "Manager " + managerName + " marked Mismatch on " + reportId + " as [" + cleanVerdict + "] — Note: " + comment, "tab-shifts", true, reportId, "Management_Audit");
      }
      safeWriteMasterLog_("Manager_Audit", "Mismatch Verdict: " + cleanVerdict, cleanVerdict, "Report " + reportId + " marked [" + cleanVerdict + "] by " + managerName + ": " + comment, reportId, cleanVerdict, comment, "-", "Normal", "Manager_Audit");
      return { success: true, message: "✅ Mismatch on " + reportId + " marked as [" + cleanVerdict + "]!" };
    }
  }
  return { success: false, message: "Report not found." };
}

function webReviewOvertimeAudit(otId, verdict, comment, managerEmail, managerName) {
  if (!comment || !comment.trim()) return { success: false, message: "⚠️ Mandatory comment required." };
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var otSheet = ss.getSheetByName("Overtimes_Log");
  if (!otSheet || otSheet.getLastRow() <= 1) return { success: false, message: "Not found." };
  var nowStr = fmtCairo_(new Date(), "MM/dd/yyyy hh:mm a");
  var cleanVerdict = (verdict === "Valid") ? "Valid" : "Invalid";

  var data = otSheet.getRange(2, 1, otSheet.getLastRow() - 1, Math.max(otSheet.getLastColumn(), 15)).getValues();
  for (var i = 0; i < data.length; i++) {
    if (data[i][0].toString().trim() === otId) {
      var r = i + 2;
      otSheet.getRange(r, 14, 1, 2).setValues([[cleanVerdict, managerName + " (" + nowStr + "): " + comment]]);
      var engEm = (data[i][2] || "").toString().trim().toLowerCase();
      if (engEm) {
        pushNotificationAndEmail_(engEm, "⏱️ Overtime Audit Decision (" + otId + ")",
          "Manager " + managerName + " reviewed your overtime (" + otId + ") and marked it as [" + cleanVerdict + "] — Note: " + comment, "tab-shifts", true, otId, "Management_Audit");
      }
      safeWriteMasterLog_("Manager_Audit", "Overtime Verdict: " + cleanVerdict, cleanVerdict, "Overtime " + otId + " marked [" + cleanVerdict + "] by " + managerName + ": " + comment, otId, cleanVerdict, comment, "-", "Normal", "Manager_Audit");
      return { success: true, message: "✅ Overtime " + otId + " marked as [" + cleanVerdict + "]!" };
    }
  }
  return { success: false, message: "Overtime not found." };
}

// =============================================================================
// 5. TASKS BOARD (1-BASED CODES, RTN-1.1, TM MULTI-SHIFT DONE/PASS, ALERTS)
// =============================================================================
function detectAndNotifyMentions_(text, sourceRef, actorLabel, linkTab, excludeEmail) {
  if (!text || text.indexOf("@") === -1) return;
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var usersSheet = ss.getSheetByName("Users_Access");
    if (!usersSheet || usersSheet.getLastRow() <= 1) return;
    var uData = usersSheet.getRange(2, 1, usersSheet.getLastRow() - 1, 3).getValues();
    var lowerText = text.toLowerCase();
    for (var i = 0; i < uData.length; i++) {
      var fullName = (uData[i][1] || "").toString().trim();
      var email = (uData[i][2] || "").toString().trim().toLowerCase();
      if (!email || email === (excludeEmail || "").toLowerCase()) continue;
      var firstName = fullName.split(" ")[0].toLowerCase();
      if (lowerText.indexOf("@" + email) !== -1 || (firstName.length >= 3 && lowerText.indexOf("@" + firstName) !== -1)) {
        pushNotificationAndEmail_(email, "📣 You were mentioned in " + sourceRef,
          actorLabel + " mentioned you in (" + sourceRef + "):\n\"" + text + "\"", linkTab || "tab-work", false, sourceRef, "Ticket_Update");
      }
    }
  } catch (e) {}
}

function webCreateWorkItem(payload, userEmail, userName, userRole, delegateActorEmail) {
  var cat = payload.taskCategory || "TSK";
  var isMgrOrAdmin = userRole === "Super Admin" || userRole === "Manager" || userRole.toLowerCase().indexOf("manager") !== -1 || !!delegateActorEmail;

  if ((cat === "TM" || cat === "PRJ") && !isMgrOrAdmin) {
    return { success: false, message: "⛔ Permission Denied: Only Manager or Super Admin can create TM or PRJ items." };
  }

  if (cat !== "TM" && cat !== "PRJ") {
    var lockErr = assertUserOnActiveShift_(userEmail);
    if (lockErr) return { success: false, message: lockErr };
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var tasksSheet = ss.getSheetByName("Tasks_Board");
  var props = PropertiesService.getScriptProperties();
  var activeShift = props.getProperty("ACTIVE_SHIFT") || getAutoShift_();
  var now = new Date();
  var nowStr = fmtCairo_(now, "MM/dd/yyyy hh:mm a");
  var actorLabel = formatActorBadge_(userName, userEmail, delegateActorEmail);

  var newTaskId = (cat === "RTN") ? getNextRtnParentId_(tasksSheet) : getNextTaskIdByPrefix_(tasksSheet, cat);
  var country = payload.country || "Egypt";
  var assignedTarget = activeShift;
  var initialStatus = "Pending";
  var storedWorkType = cat;
  var schedMeta = {}, srcDetails = {}, wfSteps = [], windowStr = "-";
  var itemsCnt = parseInt(payload.ticketsCount, 10) || 1;

  if (cat === "TSK") {
    if (payload.assignMode === "OTHER_SHIFT") {
      assignedTarget = payload.targetShift + " (" + payload.targetDate + ")";
      initialStatus = "Prepared";
      schedMeta = { mode: "PREPARED_SHIFT", targetShift: payload.targetShift, targetDate: payload.targetDate, recurrence: "Once" };
    } else {
      assignedTarget = activeShift;
      initialStatus = "Pending";
    }
    srcDetails = {
      sourceChannel: payload.sourceChannel || "-",
      providerOrChannel: payload.providerOrChannel || "-",
      privatePerson: payload.privatePerson || "",
      privateTeam: payload.privateTeam || ""
    };
  } else if (cat === "RTN") {
    assignedTarget = payload.targetShift || activeShift;
    initialStatus = "Prepared";
    storedWorkType = "RTN-Parent";
    schedMeta = {
      mode: "ROUTINE", recurrence: payload.recurrenceType || "Once",
      frequency: payload.recurrenceFreq || "Once",
      selectedDays: payload.selectedDays || [],
      selectedDates: payload.selectedDates || "",
      scheduleDetail: payload.recurrenceDetail || "-",
      nextRunDate: payload.nextRunDate || fmtCairo_(now, "yyyy-MM-dd"),
      runTime: payload.runTime || "10:00",
      lastDispatchedDate: ""
    };
  } else if (cat === "TM" || cat === "PRJ") {
    assignedTarget = (payload.targetsList || []).join(", ") || activeShift;
    initialStatus = "In Progress (0%)";
    windowStr = (payload.startDate || "-") + " ➔ " + (payload.endDate || "-") + " (" + (payload.shiftsCount || 1) + " Shifts)";
    wfSteps = (payload.stepsList || []).map(function(st, idx) {
      return { stepNum: idx + 1, title: st.title, assignedTo: st.assignedTo, done: false, doneBy: "", doneAt: "", comment: "" };
    });
  }

  var titleOrProv = payload.itemName || payload.providerOrChannel || payload.sourceChannel || "General";
  var timeline = [{ at: nowStr, by: actorLabel, creatorEmail: userEmail.toLowerCase(), shift: activeShift, action: "Created [" + storedWorkType + "] (" + country + ")", note: payload.description }];

  tasksSheet.appendRow([
    newTaskId, now, payload.followUpRef || "-", titleOrProv,
    payload.description, activeShift + " (" + actorLabel + ")", assignedTarget,
    payload.priority || "Normal", payload.actionStep || "-", "",
    payload.sourceChannel || cat, initialStatus, 0,
    storedWorkType, userEmail.toLowerCase(), JSON.stringify(timeline),
    country, JSON.stringify(schedMeta), JSON.stringify(srcDetails),
    JSON.stringify(wfSteps), payload.attachmentInfo || "-", windowStr, "-", itemsCnt, userName
  ]);

  if (delegateActorEmail && delegateActorEmail.toLowerCase() !== userEmail.toLowerCase()) {
    pushNotificationAndEmail_(userEmail, "👁️ Act-As Action: Created (" + newTaskId + ")",
      delegateActorEmail + " created [" + titleOrProv + "] (" + newTaskId + ") while acting on your profile.", "tab-work", false, newTaskId, "Act_As");
  }
  if (cat === "RTN") {
    pushNotificationAndEmail_("ALL_TEAM", "⏰ Routine Task Scheduled (" + newTaskId + ") -> " + assignedTarget,
      actorLabel + " scheduled Routine [" + titleOrProv + "] assigned to " + assignedTarget + " shift.", "tab-work", false, newTaskId, "Routine_Task");
  }
  detectAndNotifyMentions_(payload.description + " " + (payload.actionStep || ""), newTaskId, actorLabel, "tab-work", userEmail);
  safeWriteMasterLog_("Tasks_Board", "Created " + cat + " Item", "Success", "Created " + newTaskId + " by " + actorLabel, newTaskId, initialStatus, payload.description, delegateActorEmail || "-", "Normal", "Tasks_Board");
  return { success: true, taskId: newTaskId, message: "✅ " + cat + " (" + newTaskId + ") created!" };
}

function webEditPreparedRtn(taskId, payload, userEmail, userName) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var tasksSheet = ss.getSheetByName("Tasks_Board");
  var nowStr = fmtCairo_(new Date(), "MM/dd/yyyy hh:mm a");
  var data = tasksSheet.getRange(2, 1, tasksSheet.getLastRow() - 1, Math.max(tasksSheet.getLastColumn(), 24)).getValues();

  for (var i = 0; i < data.length; i++) {
    if ((data[i][0] || "").toString().trim() === taskId) {
      var r = i + 2;
      var creatorEmail = (data[i][14] || "").toString().trim().toLowerCase();
      var isCreator = (creatorEmail === userEmail.toLowerCase()) || isUserSuperAdmin_(userEmail);
      var meta = {};
      try { meta = JSON.parse((data[i][17] || "{}").toString()); } catch (e) {}

      if (payload.nextRunDate) meta.nextRunDate = payload.nextRunDate;
      if (payload.runTime) meta.runTime = payload.runTime;
      tasksSheet.getRange(r, 18).setValue(JSON.stringify(meta));
      if (payload.targetShift) tasksSheet.getRange(r, 7).setValue(payload.targetShift);

      if (isCreator) {
        if (payload.title) tasksSheet.getRange(r, 4).setValue(payload.title);
        if (payload.description) tasksSheet.getRange(r, 5).setValue(payload.description);
      }

      var tl = [];
      try { tl = JSON.parse((data[i][15] || "[]").toString()); } catch (e) {}
      tl.push({ at: nowStr, by: userName, shift: payload.targetShift || data[i][6], action: "Edited Prepared RTN", note: "Updated schedule to " + meta.nextRunDate + " " + meta.runTime });
      tasksSheet.getRange(r, 16).setValue(JSON.stringify(tl));

      safeWriteMasterLog_("Tasks_Board", "Edited Prepared RTN", "Success", "Updated " + taskId + " by " + userName, taskId, "Edited", meta.nextRunDate + " " + meta.runTime, "-", "Normal", "Tasks_Board");
      return { success: true, message: "✅ Routine (" + taskId + ") updated!" };
    }
  }
  return { success: false, message: "Routine not found." };
}

function webStopPreparedRtn(taskId, stopScope, stopReason, comment, userEmail, userName) {
  if (!comment || !comment.trim()) return { success: false, message: "⚠️ Clarification comment is mandatory." };
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var tasksSheet = ss.getSheetByName("Tasks_Board");
  var nowStr = fmtCairo_(new Date(), "MM/dd/yyyy hh:mm a");
  var data = tasksSheet.getRange(2, 1, tasksSheet.getLastRow() - 1, Math.max(tasksSheet.getLastColumn(), 24)).getValues();

  for (var i = 0; i < data.length; i++) {
    if ((data[i][0] || "").toString().trim() === taskId) {
      var r = i + 2;
      var meta = {};
      try { meta = JSON.parse((data[i][17] || "{}").toString()); } catch (e) {}
      var tl = [];
      try { tl = JSON.parse((data[i][15] || "[]").toString()); } catch (e) {}

      if (stopScope === "THIS_ONLY") {
        var curDate = new Date((meta.nextRunDate || fmtCairo_(new Date(), "yyyy-MM-dd")) + "T00:00:00");
        var stepDays = meta.frequency === "Weekly" ? 7 : (meta.frequency === "Monthly" ? 30 : 1);
        curDate.setDate(curDate.getDate() + stepDays);
        meta.nextRunDate = fmtCairo_(curDate, "yyyy-MM-dd");
        tasksSheet.getRange(r, 18).setValue(JSON.stringify(meta));
        tl.push({ at: nowStr, by: userName, shift: data[i][6], action: "Skipped Next Occurrence (" + stopReason + ")", note: comment });
      } else {
        tasksSheet.getRange(r, 12).setValue("Stopped (" + stopReason + ")");
        tl.push({ at: nowStr, by: userName, shift: data[i][6], action: "Stopped Permanently (" + stopReason + ")", note: comment });
      }

      tasksSheet.getRange(r, 16).setValue(JSON.stringify(tl));
      safeWriteMasterLog_("Tasks_Board", "Stopped Prepared RTN", "Success", taskId + " [" + stopScope + " - " + stopReason + "] by " + userName, taskId, stopScope, comment, "-", "Normal", "Tasks_Board");
      return { success: true, message: "✅ Routine (" + taskId + ") updated (" + stopScope + ")!" };
    }
  }
  return { success: false, message: "Routine not found." };
}

function webUpdateWorkItem(taskId, newStatus, comment, subReason, stepIndex, userEmail, userName, delegateActorEmail) {
  var lockErr = assertUserOnActiveShift_(userEmail);
  if (lockErr) return { success: false, message: lockErr };

  comment = (comment || "").toString().trim();
  if (!comment) return { success: false, message: "⛔ Comment Required: Please explain the update or issue clearly." };

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var tasksSheet = ss.getSheetByName("Tasks_Board");
  var props = PropertiesService.getScriptProperties();
  var activeShift = props.getProperty("ACTIVE_SHIFT") || "WebPortal";
  var nowStr = fmtCairo_(new Date(), "MM/dd/yyyy hh:mm a");
  var actorLabel = formatActorBadge_(userName, userEmail, delegateActorEmail);

  var data = tasksSheet.getRange(2, 1, tasksSheet.getLastRow() - 1, Math.max(tasksSheet.getLastColumn(), 24)).getValues();
  for (var i = 0; i < data.length; i++) {
    if ((data[i][0] || "").toString().trim() === taskId) {
      var r = i + 2;
      var workType = (data[i][13] || "TSK").toString().trim();
      if (taskId.indexOf("RTN-") === 0 && workType !== "RTN-Parent") workType = "RTN";
      else if (taskId.indexOf("TM-") === 0) workType = "TM";
      else if (taskId.indexOf("PRJ-") === 0) workType = "PRJ";

      var oldStatus = (data[i][11] || "").toString();
      var curCount = parseInt(data[i][12], 10) || 0;
      var creatorEmail = (data[i][14] || "").toString().trim().toLowerCase();

      var timeline = [];
      try { timeline = JSON.parse((data[i][15] || "[]").toString()); } catch (e) {}
      if (!creatorEmail && timeline.length > 0 && timeline[0].creatorEmail) creatorEmail = timeline[0].creatorEmail;

      var finalStatus = newStatus;
      var actionLabel = oldStatus + " ➔ " + newStatus;

      if (workType === "RTN") {
        finalStatus = newStatus === "Issued" ? "Closed (Issued)" : "Resolved";
        actionLabel = "RTN Submitted & Closed [" + newStatus + "]";
      } else if (workType === "TM" || workType === "PRJ") {
        var wfSteps = [];
        try { wfSteps = JSON.parse((data[i][19] || "[]").toString()); } catch (e) {}
        var idx = parseInt(stepIndex, 10);

        if (newStatus === "Work On") {
          var curDoneCnt = wfSteps.filter(function(s) { return s.done; }).length;
          var curPct = wfSteps.length > 0 ? Math.round((curDoneCnt / wfSteps.length) * 100) : 0;
          finalStatus = "In Progress (" + curPct + "%)";
          actionLabel = "Work On Progress Logged (" + curPct + "%)";
        } else if (newStatus === "Carry Over") {
          var tmCarryReason = subReason || "Workload";
          finalStatus = "Carry Over";
          actionLabel = "Carry Over [" + tmCarryReason + "]";
        } else {
          if (!isNaN(idx) && wfSteps[idx]) {
            wfSteps[idx].done = true;
            wfSteps[idx].doneBy = actorLabel + " (" + activeShift + ")";
            wfSteps[idx].doneAt = nowStr;
            wfSteps[idx].comment = comment;
          }
          var doneCnt = wfSteps.filter(function(s) { return s.done; }).length;
          var pct = (newStatus === "Resolved" || wfSteps.length === 0) ? 100 : Math.round((doneCnt / wfSteps.length) * 100);
          if (pct >= 100 || newStatus === "Resolved") {
            finalStatus = "Resolved";
            actionLabel = "All Steps Completed ➔ Resolved (100%)";
          } else {
            finalStatus = "In Progress (" + pct + "%)";
            var nextShiftToPass = getNextShiftName_(activeShift);
            var passedTrail = appendAssigneeArrowTrail_(data[i][6], nextShiftToPass, finalStatus);
            tasksSheet.getRange(r, 7).setValue(passedTrail);
            actionLabel = "Step #" + (idx + 1) + " Done (" + pct + "%) ➔ Passed to " + nextShiftToPass;
          }
          tasksSheet.getRange(r, 20).setValue(JSON.stringify(wfSteps));
        }
      } else {
        if (newStatus === "Carry Over") {
          var carryReason = subReason || "Workload";
          finalStatus = "Carry Over";
          actionLabel = "Carry Over [" + carryReason + "]";
        } else if (newStatus === "Work On" || newStatus === "In Progress") {
          finalStatus = "In Progress";
          actionLabel = "Work On Update (" + oldStatus + " ➔ In Progress)";
        } else {
          actionLabel = oldStatus + " ➔ " + newStatus;
        }
      }

      timeline.push({ at: nowStr, by: actorLabel + " (" + activeShift + ")", shift: activeShift, action: actionLabel, note: comment });
      tasksSheet.getRange(r, 10).setValue("[" + activeShift + " - " + actorLabel + "]: " + comment);
      tasksSheet.getRange(r, 12).setValue(finalStatus);
      tasksSheet.getRange(r, 13).setValue(curCount + 1);
      tasksSheet.getRange(r, 16).setValue(JSON.stringify(timeline));
      SpreadsheetApp.flush();
      detectAndNotifyMentions_(comment, taskId, actorLabel, "tab-work", userEmail);
      safeWriteMasterLog_("Tasks_Board", "Task Updated", "Success", taskId + ": " + actionLabel + " by " + actorLabel, taskId, finalStatus, comment, delegateActorEmail || "-", "Normal", "Tasks_Board");
      return { success: true, message: "✅ " + taskId + " updated (" + actionLabel + ")!" };
    }
  }
  return { success: false, message: "Task not found." };
}

function webBulkUpdateWorkItems(taskIds, newStatus, comment, subReason, userEmail, userName, delegateActorEmail) {
  if (!taskIds || taskIds.length === 0) return { success: false, message: "No tasks selected." };
  var prefixes = {};
  taskIds.forEach(function(id) { prefixes[id.split("-")[0]] = true; });
  if (Object.keys(prefixes).length > 1) {
    return { success: false, message: "⛔ Bulk Rule: Selected tasks must be of the SAME type (e.g., all TSK- or all RTN-)." };
  }
  var okCount = 0;
  for (var i = 0; i < taskIds.length; i++) {
    var res = webUpdateWorkItem(taskIds[i], newStatus, comment, subReason, "", userEmail, userName, delegateActorEmail);
    if (res.success) okCount++;
    else if (i === 0) return res;
  }
  return { success: true, message: "✅ Bulk Updated " + okCount + " tasks (" + Object.keys(prefixes)[0] + ") to [" + newStatus + "]!" };
}

function webCreatePersonalAlert(payload, userEmail, userName, isManagerBroadcast) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var pAlSheet = ss.getSheetByName("Personal_Alerts");

  if (!isManagerBroadcast) {
    var lockErr = assertUserOnActiveShift_(userEmail);
    if (lockErr) return { success: false, message: lockErr };
  }

  var targets = [];
  if (isManagerBroadcast) {
    if (payload.targetScope === "ALL_TEAM") {
      var usersSheet = ss.getSheetByName("Users_Access");
      var uData = usersSheet.getRange(2, 1, usersSheet.getLastRow() - 1, 9).getValues();
      for (var u = 0; u < uData.length; u++) {
        var em = (uData[u][2] || "").toString().trim().toLowerCase();
        var role = (uData[u][5] || "").toString().trim();
        if (em && role !== "Manager" && role !== "Super Admin" && uData[u][8] === "Active") targets.push(em);
      }
    } else {
      targets = payload.targetEmails || [];
    }
  } else {
    targets = [userEmail.toLowerCase()];
  }

  var createdIds = [];
  targets.forEach(function(tEm) {
    var alId = getNextCodeStartingAt1_(pAlSheet, 1, "ALR");
    pAlSheet.appendRow([
      alId, new Date(), tEm.toLowerCase(), payload.title, payload.country || "Egypt",
      payload.details, new Date(payload.triggerAt), "Active",
      isManagerBroadcast ? "Manager Alert" : "Personal Alert", "[]"
    ]);
    createdIds.push(alId);
  });

  return { success: true, message: "🔔 Alert (" + createdIds.join(", ") + ") scheduled for " + targets.length + " recipient(s)!" };
}

function webRespondPersonalAlert(alertId, action, newTriggerStr, comment, userEmail) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var pAlSheet = ss.getSheetByName("Personal_Alerts");
  var nowStr = fmtCairo_(new Date(), "MM/dd/yyyy hh:mm a");
  var data = pAlSheet.getRange(2, 1, pAlSheet.getLastRow() - 1, Math.max(pAlSheet.getLastColumn(), 10)).getValues();

  for (var i = 0; i < data.length; i++) {
    if (data[i][0].toString() === alertId && data[i][2].toString().toLowerCase() === userEmail.toLowerCase()) {
      var r = i + 2;
      var ringHist = [];
      try { ringHist = JSON.parse((data[i][9] || "[]").toString()); } catch (e) {}
      ringHist.push({ at: nowStr, action: action, note: comment || "-" });
      pAlSheet.getRange(r, 10).setValue(JSON.stringify(ringHist));

      if (action === "DONE") {
        if (!comment || !comment.trim()) return { success: false, message: "⚠️ Comment is mandatory when marking Alert as Done." };
        pAlSheet.getRange(r, 8).setValue("Done");
        return { success: true, message: "✅ Alert (" + alertId + ") marked as Done & archived in Prepared Alerts!" };
      }
      if (action === "CHECK_5M") {
        pAlSheet.getRange(r, 7).setValue(new Date(new Date().getTime() + 300000));
        return { success: true, message: "⏳ Snoozed 5 minutes." };
      }
      if (action === "RETIME" && newTriggerStr) {
        pAlSheet.getRange(r, 7).setValue(new Date(newTriggerStr));
        return { success: true, message: "🕒 Rescheduled!" };
      }
    }
  }
  return { success: false, message: "Not found." };
}

// =============================================================================
// 6. MANAGER AUDIT & CONCERN MODE + GOOGLE CALENDAR & GOOGLE MEET INTEGRATION
// =============================================================================
function webCheckEngineerAvailabilityOnDate(engEmail, dateStr) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var schedSheet = ss.getSheetByName("Shift_Schedule");
  var em = engEmail.toLowerCase();
  if (!schedSheet || schedSheet.getLastRow() <= 1) {
    return { onShift: false, statusText: "No published schedule found for " + dateStr };
  }
  var data = schedSheet.getRange(2, 1, schedSheet.getLastRow() - 1, 10).getValues();
  for (var i = 0; i < data.length; i++) {
    var dVal = fmtCairo_(data[i][0], "yyyy-MM-dd");
    if (dVal === dateStr) {
      var shf = (data[i][2] || "").toString();
      var e1 = (data[i][3] || "").toString().toLowerCase();
      var e2 = (data[i][4] || "").toString().toLowerCase();
      var p1 = (data[i][5] || "").toString().toLowerCase();
      var p2 = (data[i][6] || "").toString().toLowerCase();
      if (e1.indexOf(em) !== -1 || e2.indexOf(em) !== -1) {
        return { onShift: true, shift: shf, statusText: "✅ On Shift (" + shf + " Shift) on " + dateStr };
      }
      if (p1.indexOf(em) !== -1 || p2.indexOf(em) !== -1) {
        return { onShift: false, shift: "OFF / PTO", statusText: "⚠️ OFF / PTO on " + dateStr + " (" + (data[i][5] || data[i][6]) + ")" };
      }
    }
  }
  return { onShift: false, shift: "Unscheduled", statusText: "⚠️ Not scheduled on a shift on " + dateStr };
}

function webSubmitAuditConcernsAndCreateMeet(payload, managerEmail, managerName) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var conSheet = ss.getSheetByName("Audit_Concerns_Log");
  var now = new Date();
  var meetingCode = getNextCodeStartingAt1_(conSheet, 2, "CMTG");

  var startDt = new Date(payload.meetingDate + "T" + payload.meetingTime + ":00");
  var endDt = new Date(startDt.getTime() + 30 * 60000);
  var meetLink = payload.manualMeetLink || "";
  var calEventId = "-";

  try {
    var cal = CalendarApp.getDefaultCalendar();
    var summaryTitle = "Concern Discussion Meeting — " + payload.engineerName + " (" + meetingCode + ")";
    var descBody = "Manager Audit & Concern Discussion Session (" + meetingCode + ")\n" +
                   "Please approve this meeting in the Tech Support Team Portal to add it to your shift schedule.\n\n" +
                   (meetLink ? ("Google Meet Link: " + meetLink) : "");
    var ev = cal.createEvent(summaryTitle, startDt, endDt, {
      description: descBody,
      guests: payload.engineerEmail + "," + managerEmail,
      sendInvites: true
    });
    calEventId = ev.getId();
    if (!meetLink && ev.getHangoutLink) {
      meetLink = ev.getHangoutLink() || "https://meet.google.com/new";
    }
  } catch (calErr) {
    Logger.log("Calendar sync note: " + calErr);
    if (!meetLink) meetLink = "https://meet.google.com/new";
  }

  (payload.items || []).forEach(function(item) {
    var conId = getNextCodeStartingAt1_(conSheet, 1, "CON");
    conSheet.appendRow([
      conId, meetingCode, payload.engineerEmail.toLowerCase(), payload.engineerName,
      item.refId || "-", item.refType || "General", item.comment,
      payload.meetingDate, payload.meetingTime, meetLink, calEventId,
      "Pending Engineer Approval", "Pending", "-", managerName, now
    ]);
  });

  pushNotificationAndEmail_(payload.engineerEmail, "🚩 Concern Discussion Meeting Scheduled (" + meetingCode + ")",
    "Manager " + managerName + " scheduled a Concern Discussion Meeting with you on " + payload.meetingDate + " at " + payload.meetingTime + ".\n" +
    "Google Meet Link: " + meetLink + "\n\n" +
    "⚠️ Important: Please open 'Shifts & Operations' on the portal and click 'Approve & Add to My Shift' so it is added to your shift schedule.",
    "tab-shifts", true, meetingCode, "Management_Audit");

  safeWriteMasterLog_("Manager_Audit", "Concern Session Created (" + meetingCode + ")", "Pending Approval",
    "Scheduled meeting on " + payload.meetingDate + " " + payload.meetingTime + " with " + payload.engineerName + " (" + (payload.items || []).length + " concern points)",
    meetingCode, "Sent to Engineer", "-", "-", "Normal", "Manager_Audit");

  return { success: true, message: "✅ Concern Meeting (" + meetingCode + ") created on Google Calendar & invite sent to " + payload.engineerName + "!" };
}

function webEngineerApproveConcernMeeting(meetingCode, engEmail, engName) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var conSheet = ss.getSheetByName("Audit_Concerns_Log");
  var tasksSheet = ss.getSheetByName("Tasks_Board");
  var now = new Date();
  var nowStr = fmtCairo_(now, "MM/dd/yyyy hh:mm a");

  var data = conSheet.getRange(2, 1, conSheet.getLastRow() - 1, 16).getValues();
  var mtgDate = "", mtgTime = "", meetLink = "", mgrName = "";
  var updated = 0;

  for (var i = 0; i < data.length; i++) {
    if ((data[i][1] || "").toString().trim() === meetingCode && (data[i][2] || "").toString().trim().toLowerCase() === engEmail.toLowerCase()) {
      conSheet.getRange(i + 2, 12).setValue("Approved by Engineer (" + nowStr + ")");
      mtgDate = fmtCairo_(data[i][7], "yyyy-MM-dd");
      mtgTime = data[i][8].toString();
      meetLink = data[i][9].toString();
      mgrName = data[i][14].toString();
      updated++;
    }
  }
  if (updated === 0) return { success: false, message: "Meeting not found." };

  var tskId = getNextTaskIdByPrefix_(tasksSheet, "TSK");
  var desc = "1:1 Manager Concern Discussion Meeting (" + meetingCode + ") with " + mgrName + " at " + mtgTime + " | Meet Link: " + meetLink;
  var tl = [{ at: nowStr, by: engName, creatorEmail: engEmail.toLowerCase(), shift: "Meeting", action: "Confirmed Concern Meeting", note: desc }];
  tasksSheet.appendRow([
    tskId, now, meetingCode, "Google Meet (" + meetingCode + ")", desc, "Manager (" + mgrName + ")",
    engName + " (" + engEmail + ")", "High", "Join Google Meet at " + mtgTime, "", "Manager Meeting",
    "Pending", 0, "TSK", engEmail.toLowerCase(), JSON.stringify(tl), "Egypt", "{}", "{}", "[]", meetLink, mtgDate + " " + mtgTime, meetingCode, 1, engName
  ]);

  pushNotificationAndEmail_("MANAGEMENT", "✅ Engineer Confirmed Concern Meeting (" + meetingCode + ")",
    engName + " approved & confirmed attendance for Concern Meeting (" + meetingCode + ") on " + mtgDate + " at " + mtgTime + ".", "tab-management", false, meetingCode, "Management_Audit");

  return { success: true, message: "✅ Meeting confirmed! Added as task (" + tskId + ") on your shift schedule." };
}

function webEvaluateConcernVerdict(concernId, verdict, feedback, managerEmail, managerName) {
  if (!feedback || !feedback.trim()) return { success: false, message: "⚠️ Post-meeting feedback is required." };
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var conSheet = ss.getSheetByName("Audit_Concerns_Log");
  var nowStr = fmtCairo_(new Date(), "MM/dd/yyyy hh:mm a");
  var cleanVerdict = (verdict === "Valid") ? "Valid" : "Invalid";

  var data = conSheet.getRange(2, 1, conSheet.getLastRow() - 1, 16).getValues();
  for (var i = 0; i < data.length; i++) {
    if ((data[i][0] || "").toString().trim() === concernId) {
      var r = i + 2;
      conSheet.getRange(r, 13, 1, 2).setValues([[cleanVerdict, feedback + " (By " + managerName + " at " + nowStr + ")"]]);
      var engEm = (data[i][2] || "").toString().trim().toLowerCase();
      pushNotificationAndEmail_(engEm, "📋 Post-Meeting Concern Outcome (" + concernId + ")",
        "Manager " + managerName + " finalized Concern (" + concernId + ") as [" + cleanVerdict + "]: " + feedback, "tab-dashboard", false, concernId, "Management_Audit");
      safeWriteMasterLog_("Manager_Audit", "Concern Verdict: " + cleanVerdict, cleanVerdict, concernId + " evaluated as [" + cleanVerdict + "]: " + feedback, concernId, cleanVerdict, feedback, "-", "Normal", "Manager_Audit");
      return { success: true, message: "✅ Concern (" + concernId + ") marked as [" + cleanVerdict + "]!" };
    }
  }
  return { success: false, message: "Concern not found." };
}

// =============================================================================
// 7. SUNDAY WEEKLY REPORT COMPILER & DISPATCHER (fintech.technicalsupport@maxab.io)
// =============================================================================
function webGenerateAndSendWeeklyReport(targetYear, targetWeek, senderEmail, senderName) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var wkSheet = ss.getSheetByName("Weekly_Reports_Archive");
  var now = new Date();
  var yr = targetYear || parseInt(fmtCairo_(now, "yyyy"), 10);
  var wkNum = targetWeek || parseInt(fmtCairo_(now, "w"), 10);

  var state = JSON.parse(getFullEnterpriseState(senderEmail || WEEKLY_REPORT_EMAIL_V9));
  var allTasks = state.tasks || [];
  var resolvedCnt = allTasks.filter(function(t) { return t.status === "Resolved" || t.status === "Closed"; }).length;
  var openCnt = allTasks.filter(function(t) { return t.status !== "Resolved" && t.status !== "Closed" && t.status !== "Prepared"; }).length;
  var validOtMins = (state.overtimeCycle && state.overtimeCycle.validRecords ? state.overtimeCycle.validRecords : []).reduce(function(a, b) { return a + (b.minutes || 0); }, 0);
  var validConcerns = (state.concerns || []).filter(function(c) { return c.postMeetingVerdict === "Valid"; }).length;

  var repCode = "WKR-" + yr + "-W" + wkNum;
  var periodLabel = "Week #" + wkNum + " (" + yr + ")";
  var summaryText =
    "📊 MaxAB Tech Support Weekly Operations Report — " + periodLabel + "\n" +
    "• Total Tasks Handled: " + allTasks.length + " (Resolved: " + resolvedCnt + " | Open: " + openCnt + ")\n" +
    "• Valid Overtime Minutes (Current Cycle): " + validOtMins + " mins\n" +
    "• Handover Reports Logged: " + (state.handoverReports || []).length + "\n" +
    "• Valid Audit Concerns: " + validConcerns;

  wkSheet.appendRow([repCode, yr, wkNum, periodLabel, summaryText, JSON.stringify({ resolved: resolvedCnt, open: openCnt, validOtMins: validOtMins }), WEEKLY_REPORT_EMAIL_V9, now, senderName || "Manager"]);

  try {
    MailApp.sendEmail({
      to: WEEKLY_REPORT_EMAIL_V9,
      subject: "📊 Weekly Tech Support Operations Report — " + periodLabel,
      body: summaryText
    });
  } catch (e) { Logger.log("Weekly email skip: " + e); }

  pushNotificationAndEmail_("ALL_TEAM", "📊 Weekly Team Report Published (" + periodLabel + ")",
    "Weekly report (" + repCode + ") has been reviewed and published to the Team Dashboard.", "tab-dashboard", false, repCode, "Schedule_Leave");

  return { success: true, message: "✅ Weekly Report (" + repCode + ") sent to " + WEEKLY_REPORT_EMAIL_V9 + " & published on Dashboard!" };
}

// =============================================================================
// 8. PAGINATED MASTER SYSTEM LOGS & NOTIFICATIONS AUDIT CENTER
// =============================================================================
function webGetFilteredMasterLogs(filters) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var logSheet = ss.getSheetByName("Master_System_Log");
  if (!logSheet || logSheet.getLastRow() <= 1) return JSON.stringify({ rows: [], total: 0, page: 1, totalPages: 1 });

  var cols = Math.max(logSheet.getLastColumn(), 15);
  var data = logSheet.getRange(2, 1, logSheet.getLastRow() - 1, cols).getValues();
  var viewerEmail = (filters.viewerEmail || "").toString().trim().toLowerCase();
  var isMgmt = !!filters.isManagementViewer;

  var filtered = [];
  for (var i = data.length - 1; i >= 0; i--) {
    var ts = data[i][0] instanceof Date ? data[i][0] : new Date(data[i][0]);
    var dStr = !isNaN(ts.getTime()) ? fmtCairo_(ts, "yyyy-MM-dd") : "";
    var tStr = !isNaN(ts.getTime()) ? fmtCairo_(ts, "MM/dd/yyyy hh:mm a") : (data[i][0] || "").toString();
    var tag = (data[i][13] || "Normal").toString().trim() || "Normal";
    var cat = (data[i][14] || "General").toString().trim() || "General";
    var eng = (data[i][8] || "").toString();
    var det = (data[i][5] || "").toString();

    if (!isMgmt && viewerEmail && eng.toLowerCase().indexOf(viewerEmail) === -1 && det.toLowerCase().indexOf(viewerEmail) === -1) {
      continue;
    }

    if (filters.dateFrom && dStr < filters.dateFrom) continue;
    if (filters.dateTo && dStr > filters.dateTo) continue;
    if (filters.shift && filters.shift !== "ALL" && (data[i][7] || "").toString() !== filters.shift) continue;
    if (filters.tag && filters.tag !== "ALL" && tag !== filters.tag) continue;
    if (filters.category && filters.category !== "ALL" && cat !== filters.category) continue;
    if (filters.agent && eng.toLowerCase().indexOf(filters.agent.toLowerCase()) === -1 && det.toLowerCase().indexOf(filters.agent.toLowerCase()) === -1) continue;

    filtered.push({
      timestamp: tStr, logId: (data[i][1] || "").toString(), source: (data[i][2] || "").toString(),
      action: (data[i][3] || "").toString(), outcome: (data[i][4] || "").toString(),
      details: det, shift: (data[i][7] || "").toString(),
      agent: eng, refId: (data[i][9] || "").toString(),
      adminNote: (data[i][12] || "-").toString(), logTag: tag, category: cat
    });
  }

  var total = filtered.length;
  var pageSize = 100;
  var page = Math.max(1, parseInt(filters.page || "1", 10));
  var totalPages = Math.max(1, Math.ceil(total / pageSize));
  if (page > totalPages) page = totalPages;

  var pageRows = filters.showAll ? filtered : filtered.slice((page - 1) * pageSize, page * pageSize);
  return JSON.stringify({ rows: pageRows, total: total, page: page, totalPages: totalPages });
}

function webGetAdminNotificationsAudit(filters) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var notifSheet = ss.getSheetByName("Notifications_Center");
  if (!notifSheet || notifSheet.getLastRow() <= 1) return JSON.stringify({ rows: [] });

  var cols = Math.max(notifSheet.getLastColumn(), 11);
  var data = notifSheet.getRange(2, 1, notifSheet.getLastRow() - 1, cols).getValues();
  var dayNames = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];
  var rows = [];

  for (var i = data.length - 1; i >= 0; i--) {
    var nId = (data[i][0] || "").toString().trim();
    if (!nId) continue;
    var sentDt = data[i][1] instanceof Date ? data[i][1] : new Date(data[i][1]);
    var validSent = !isNaN(sentDt.getTime());
    var dateOnly = validSent ? fmtCairo_(sentDt, "yyyy-MM-dd") : "";
    var sentAtStr = validSent ? fmtCairo_(sentDt, "MM/dd/yyyy hh:mm a") : (data[i][1] || "").toString();
    var dayName = validSent ? dayNames[sentDt.getDay()] : "-";

    var targetEm = (data[i][2] || "").toString().trim().toLowerCase();
    var title = (data[i][3] || "").toString();
    var msg = (data[i][4] || "").toString();
    var status = (data[i][6] || "Unread").toString();
    var readAtVal = data[i][8] instanceof Date ? fmtCairo_(data[i][8], "MM/dd/yyyy hh:mm a") : (data[i][8] || "-").toString();
    var shiftVal = (data[i][9] || "System").toString();
    var nTypeVal = (data[i][10] || "General").toString();

    if (filters.engineer && filters.engineer !== "ALL" && targetEm.indexOf(filters.engineer.toLowerCase()) === -1) continue;
    if (filters.dateFrom && dateOnly && dateOnly < filters.dateFrom) continue;
    if (filters.dateTo && dateOnly && dateOnly > filters.dateTo) continue;
    if (filters.day && filters.day !== "ALL" && dayName !== filters.day) continue;
    if (filters.shift && filters.shift !== "ALL" && shiftVal !== filters.shift) continue;
    if (filters.type && filters.type !== "ALL" && nTypeVal !== filters.type) continue;
    if (filters.status && filters.status !== "ALL" && status !== filters.status) continue;

    rows.push({
      notifId: nId,
      targetEmail: targetEm,
      title: title,
      message: msg,
      dayName: dayName,
      shift: shiftVal,
      notifType: nTypeVal,
      sentAt: sentAtStr,
      status: status,
      readAt: (status === "Read" && readAtVal === "-") ? "Read (Legacy)" : readAtVal
    });
    if (rows.length >= 300) break;
  }

  return JSON.stringify({ rows: rows });
}

function webMarkSingleNotificationRead(notifId, email) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var notifSheet = ss.getSheetByName("Notifications_Center");
  if (!notifSheet || notifSheet.getLastRow() <= 1) return true;
  if (notifSheet.getLastColumn() < 9) notifSheet.getRange(1, 9).setValue("Read At");
  var nowStr = fmtCairo_(new Date(), "MM/dd/yyyy hh:mm a");
  var data = notifSheet.getRange(2, 1, notifSheet.getLastRow() - 1, 7).getValues();
  for (var i = 0; i < data.length; i++) {
    if ((data[i][0] || "").toString().trim() === notifId && (data[i][2] || "").toString().trim().toLowerCase() === email.toLowerCase()) {
      notifSheet.getRange(i + 2, 7).setValue("Read");
      notifSheet.getRange(i + 2, 9).setValue(nowStr);
      break;
    }
  }
  return true;
}

function webMarkSelectedNotificationsRead(notifIds, email) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var notifSheet = ss.getSheetByName("Notifications_Center");
  if (!notifSheet || notifSheet.getLastRow() <= 1) return true;
  if (notifSheet.getLastColumn() < 9) notifSheet.getRange(1, 9).setValue("Read At");
  var nowStr = fmtCairo_(new Date(), "MM/dd/yyyy hh:mm a");
  var data = notifSheet.getRange(2, 1, notifSheet.getLastRow() - 1, 7).getValues();
  for (var i = 0; i < data.length; i++) {
    if (notifIds.indexOf((data[i][0] || "").toString().trim()) !== -1 && (data[i][2] || "").toString().trim().toLowerCase() === email.toLowerCase()) {
      notifSheet.getRange(i + 2, 7).setValue("Read");
      notifSheet.getRange(i + 2, 9).setValue(nowStr);
    }
  }
  return true;
}

function webMarkNotificationsRead(email) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var notifSheet = ss.getSheetByName("Notifications_Center");
  if (!notifSheet || notifSheet.getLastRow() <= 1) return true;
  if (notifSheet.getLastColumn() < 9) notifSheet.getRange(1, 9).setValue("Read At");
  var nowStr = fmtCairo_(new Date(), "MM/dd/yyyy hh:mm a");
  var data = notifSheet.getRange(2, 1, notifSheet.getLastRow() - 1, 7).getValues();
  for (var i = 0; i < data.length; i++) {
    if ((data[i][2] || "").toString().trim().toLowerCase() === email.toLowerCase() && data[i][6] === "Unread") {
      notifSheet.getRange(i + 2, 7).setValue("Read");
      notifSheet.getRange(i + 2, 9).setValue(nowStr);
    }
  }
  return true;
}

// =============================================================================
// 9. EMERGENCY EXIT, TEMP COVERAGE HANDSHAKE & NO-SHOW COVERAGE RULES
// =============================================================================
function webSubmitEmergencyExit(payload, userEmail, userName, delegateActorEmail) {
  var lockErr = assertUserOnActiveShift_(userEmail);
  if (lockErr) return { success: false, message: lockErr };

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var exSheet = ss.getSheetByName("Emergency_Exits_Log");
  if (!exSheet) {
    exSheet = ss.insertSheet("Emergency_Exits_Log");
    exSheet.appendRow(["Exit ID", "Created At", "Shift ID", "Base Shift", "Orig Email", "Orig Name", "Exit Type", "Reason", "Details", "Start Time", "End Time", "Cover Email", "Cover Name", "Temp Code", "Status"]);
  }
  var props = PropertiesService.getScriptProperties();
  var now = new Date();
  var actorLabel = formatActorBadge_(userName, userEmail, delegateActorEmail);

  var shiftId = props.getProperty("ACTIVE_SHIFT_ID");
  var baseShift = props.getProperty("ACTIVE_SHIFT");
  var ag1 = (props.getProperty("ACTIVE_AGENT") || "").toLowerCase();
  var ag2 = (props.getProperty("ACTIVE_AGENT_2") || "").toLowerCase();
  var isDual = (ag1 !== "" && ag2 !== "");

  if (isDual) {
    var partnerEm = (userEmail.toLowerCase() === ag1) ? ag2 : ag1;
    if ((payload.coverEmail || "").toLowerCase() !== partnerEm) {
      return { success: false, message: "⛔ Dual-Shift Rule: Because 2 engineers are active on this shift, you must select your shift partner (" + partnerEm + ")." };
    }
  }

  var savedEndMs = parseInt(props.getProperty("SHIFT_END_MS") || "0", 10);
  var officialEnd = savedEndMs > 0 ? new Date(savedEndMs) : calculateShiftEndTime_(now, baseShift);
  var officialEndStr = fmtCairo_(officialEnd, "yyyy-MM-dd HH:mm");
  var isPartial = (payload.exitType === "Partial");
  var startStr = isPartial ? payload.startTime : fmtCairo_(now, "yyyy-MM-dd HH:mm");
  var endStr = isPartial ? payload.endTime : officialEndStr;

  if (isPartial) {
    var sDt = new Date(startStr.replace(" ", "T") + ":00");
    var eDt = new Date(endStr.replace(" ", "T") + ":00");
    var lastHourBoundary = new Date(officialEnd.getTime() - 60 * 60 * 1000);
    if (isNaN(sDt.getTime()) || isNaN(eDt.getTime()) || eDt <= sDt) {
      return { success: false, message: "⚠️ Please select a valid From and To time window." };
    }
    if (sDt.getTime() < (now.getTime() - 60000)) {
      return { success: false, message: "⛔ Start time cannot be in the past." };
    }
    if (eDt > lastHourBoundary) {
      return { success: false, message: "⛔ Partial exit cannot extend into the last hour of the shift. Choose 'Full Shift' instead." };
    }
  }

  var exitId = getNextCodeStartingAt1_(exSheet, 1, "EMG");
  var tempNum = parseInt(props.getProperty("TEMP_CHAIN_COUNT") || "0", 10) + 1;
  var tempCode = shiftId.split("-TMP")[0] + "-TMP" + tempNum;

  exSheet.appendRow([exitId, now, shiftId, baseShift, userEmail, actorLabel, payload.exitType, payload.reason, payload.details || "-", startStr, endStr, payload.coverEmail, payload.coverName, tempCode, "Pending Engineer Approval"]);
  pushNotificationAndEmail_(payload.coverEmail, "🚨 Urgent Shift Coverage Request (" + exitId + ")",
    actorLabel + " requested emergency coverage (" + payload.reason + " - " + payload.exitType + ") from [" + startStr + "] to [" + endStr + "] (Cairo). Open 'Shifts & Operations' to Approve or Decline.", "tab-shifts", true, exitId, "Shift_Coverage");
  safeWriteMasterLog_("Emergency_Exit", "Emergency Exit Requested", "Success", exitId + " (" + payload.exitType + ") by " + actorLabel, exitId, "Pending Approval", payload.reason, delegateActorEmail || "-", "Normal", "Emergency_Exit");
  return { success: true, message: "✅ Coverage request (" + exitId + ") sent to " + payload.coverName + "!" };
}

function webRespondEmergencyExit(exitId, approveFlag, responderEmail, responderName, delegateActorEmail) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var exSheet = ss.getSheetByName("Emergency_Exits_Log");
  var actorLabel = formatActorBadge_(responderName, responderEmail, delegateActorEmail);

  var data = exSheet.getRange(2, 1, exSheet.getLastRow() - 1, 15).getValues();
  for (var i = 0; i < data.length; i++) {
    if (data[i][0].toString() === exitId) {
      var r = i + 2;
      var origEmail = data[i][4].toString(), tempCode = data[i][13].toString();
      if (!approveFlag) {
        exSheet.getRange(r, 15).setValue("Declined by Engineer");
        pushNotificationAndEmail_(origEmail, "❌ Emergency Coverage Request Declined (" + exitId + ")",
          actorLabel + " declined your emergency exit coverage request (" + exitId + ").", "tab-shifts", true, exitId, "Shift_Coverage");
        safeWriteMasterLog_("Emergency_Exit", "Emergency Coverage Declined", "Declined", exitId + " declined by " + actorLabel, exitId, "Declined", "-", delegateActorEmail || "-", "Normal", "Emergency_Exit");
        return { success: true, message: "Coverage request declined." };
      }

      exSheet.getRange(r, 15).setValue("Approved - Ready to Start Temp");
      pushNotificationAndEmail_(origEmail, "✅ " + responderName + " Approved Coverage (" + exitId + ")",
        actorLabel + " approved your emergency exit request (" + exitId + ") and can now click 'Cover as Temp' (" + tempCode + ").", "tab-shifts", true, exitId, "Shift_Coverage");
      safeWriteMasterLog_("Emergency_Exit", "Emergency Coverage Approved", "Success", exitId + " approved by " + actorLabel + " — Ready for Cover as Temp (" + tempCode + ")", exitId, "Approved - Ready to Start Temp", "-", delegateActorEmail || "-", "Normal", "Emergency_Exit");
      return { success: true, message: "✅ Coverage Approved! Click '🛡️ Cover as Temp' now to start (" + tempCode + ") and receive active tasks." };
    }
  }
  return { success: false, message: "Not found." };
}

function webActivateApprovedTempCover(exitId, responderEmail, responderName, delegateActorEmail) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var exSheet = ss.getSheetByName("Emergency_Exits_Log");
  var tasksSheet = ss.getSheetByName("Tasks_Board");
  var historySheet = ss.getSheetByName("Shifts_History");
  var props = PropertiesService.getScriptProperties();
  var now = new Date();
  var actorLabel = formatActorBadge_(responderName, responderEmail, delegateActorEmail);

  var data = exSheet.getRange(2, 1, exSheet.getLastRow() - 1, 15).getValues();
  for (var i = 0; i < data.length; i++) {
    if (data[i][0].toString() === exitId && data[i][11].toString().toLowerCase() === responderEmail.toLowerCase()) {
      var r = i + 2;
      var origEmail = data[i][4].toString(), origName = data[i][5].toString(), exitType = data[i][6].toString(), reason = data[i][7].toString(), tempCode = data[i][13].toString(), baseShift = data[i][3].toString();

      exSheet.getRange(r, 15).setValue("Approved & Active");

      var reassignedIds = [];
      if (tasksSheet && tasksSheet.getLastRow() > 1) {
        var tData = tasksSheet.getRange(2, 1, tasksSheet.getLastRow() - 1, 13).getValues();
        for (var t = 0; t < tData.length; t++) {
          var stVal = (tData[t][11] || "").toString();
          if (tData[t][0] && stVal !== "Resolved" && stVal !== "Closed" && stVal !== "Closed (Issued)" && stVal !== "Prepared" &&
              (tData[t][6].toString().toLowerCase().indexOf(origEmail.toLowerCase()) !== -1 || tData[t][6].toString().indexOf(baseShift) !== -1)) {
            var updatedTrail = appendAssigneeArrowTrail_(tData[t][6], responderName + " [Temp]", stVal);
            tasksSheet.getRange(t + 2, 7).setValue(updatedTrail);
            reassignedIds.push(tData[t][0].toString());
          }
        }
      }
      if (reassignedIds.length > 0) {
        pushNotificationAndEmail_(responderEmail, "📋 Active Shift Tasks Assigned to You (" + reassignedIds.length + ")",
          "Active tasks automatically assigned to you during your coverage (" + tempCode + "): " + reassignedIds.join(", "), "tab-work", false, reassignedIds[0], "Shift_Coverage");
      }

      historySheet.appendRow([now, data[i][2].toString(), origEmail, baseShift, "Emergency Exit", exitType + ": " + reason, exitType === "Partial" ? "Partial Temp Out" : "Closed (Emergency)", "Covered by " + actorLabel]);
      historySheet.appendRow([now, tempCode, responderEmail, baseShift, "Temp Check In", "Covering " + origName, "Active", exitId]);
      props.setProperties({
        "ACTIVE_STATUS": "ACTIVE",
        "ACTIVE_AGENT": responderEmail,
        "ACTIVE_AGENT_2": "",
        "ACTIVE_SHIFT": baseShift,
        "ACTIVE_SHIFT_ID": tempCode
      });
      safeWriteMasterLog_("Emergency_Exit", "Cover as Temp Started", "Active", actorLabel + " started temp coverage (" + tempCode + ") for " + origName, exitId, "Active Temp", reassignedIds.length + " tasks reassigned", delegateActorEmail || "-", "Normal", "Emergency_Exit");
      return { success: true, message: "🛡️ Temp Shift (" + tempCode + ") Started! " + reassignedIds.length + " active task(s) assigned to you." };
    }
  }
  return { success: false, message: "Approved coverage request not found." };
}

function webContinueShiftAfterPartialExit(exitId, userEmail, userName) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var exSheet = ss.getSheetByName("Emergency_Exits_Log");
  var data = exSheet.getRange(2, 1, exSheet.getLastRow() - 1, 15).getValues();
  for (var i = 0; i < data.length; i++) {
    if (data[i][0].toString() === exitId && data[i][4].toString().toLowerCase() === userEmail.toLowerCase()) {
      var r = i + 2;
      var coverEmail = data[i][11].toString();
      var tempCode = data[i][13].toString();
      exSheet.getRange(r, 15).setValue("Return Requested - Awaiting Temp Approval");

      pushNotificationAndEmail_(coverEmail, "🔔 Primary Engineer Returned — Approve Shift Handback (" + exitId + ")",
        userName + " has returned and pressed 'Continue Shift'. Please open 'Shifts & Operations' and click 'Approve Return' to hand the shift & tasks back to " + userName + " and close (" + tempCode + ").", "tab-shifts", true, exitId, "Shift_Coverage");

      safeWriteMasterLog_("Emergency_Exit", "Primary Requested Continue Shift", "Pending Temp Approval", userName + " requested return of primary shift from " + coverEmail, exitId, "Return Requested", "-", "-", "Normal", "Emergency_Exit");
      return { success: true, message: "📩 Return request sent to temporary engineer (" + coverEmail + "). Once approved, your shift and tasks will resume immediately!" };
    }
  }
  return { success: false, message: "Active partial exit not found." };
}

function webApprovePrimaryReturn(exitId, approveFlag, coverEmail, coverName) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var exSheet = ss.getSheetByName("Emergency_Exits_Log");
  var tasksSheet = ss.getSheetByName("Tasks_Board");
  var historySheet = ss.getSheetByName("Shifts_History");
  var props = PropertiesService.getScriptProperties();
  var now = new Date();

  var data = exSheet.getRange(2, 1, exSheet.getLastRow() - 1, 15).getValues();
  for (var i = 0; i < data.length; i++) {
    if (data[i][0].toString() === exitId && data[i][11].toString().toLowerCase() === coverEmail.toLowerCase()) {
      var r = i + 2;
      var origShiftId = data[i][2].toString();
      var baseShift = data[i][3].toString();
      var origEmail = data[i][4].toString();
      var origName = data[i][5].toString();
      var tempCode = data[i][13].toString();

      if (!approveFlag) {
        exSheet.getRange(r, 15).setValue("Approved & Active");
        pushNotificationAndEmail_(origEmail, "⏳ Temp Engineer Not Ready Yet for Handback (" + exitId + ")",
          coverName + " is finishing an active action and will approve your return shortly.", "tab-shifts", true, exitId, "Shift_Coverage");
        return { success: true, message: "Return deferred — you remain active on (" + tempCode + ")." };
      }

      exSheet.getRange(r, 15).setValue("Returned & Primary Resumed");

      if (tasksSheet && tasksSheet.getLastRow() > 1) {
        var tData = tasksSheet.getRange(2, 1, tasksSheet.getLastRow() - 1, 13).getValues();
        for (var t = 0; t < tData.length; t++) {
          var stVal = (tData[t][11] || "").toString();
          if (tData[t][0] && stVal !== "Resolved" && stVal !== "Closed" && stVal !== "Closed (Issued)" && stVal !== "Prepared" &&
              (tData[t][6].toString().toLowerCase().indexOf(coverName.toLowerCase()) !== -1 || tData[t][6].toString().toLowerCase().indexOf(coverEmail.toLowerCase()) !== -1 || tData[t][6].toString().indexOf(baseShift) !== -1)) {
            var resumedTrail = appendAssigneeArrowTrail_(tData[t][6], origName, stVal);
            tasksSheet.getRange(t + 2, 7).setValue(resumedTrail);
          }
        }
      }

      historySheet.appendRow([now, tempCode, coverEmail, baseShift, "Temp Approved Handback", "Primary Engineer Returned", "Closed (Temp)", exitId]);
      historySheet.appendRow([now, origShiftId, origEmail, baseShift, "Continue Shift", "Resumed Primary Shift", "Active", exitId]);

      props.setProperties({
        "ACTIVE_STATUS": "ACTIVE",
        "ACTIVE_AGENT": origEmail,
        "ACTIVE_SHIFT": baseShift,
        "ACTIVE_SHIFT_ID": origShiftId
      });

      pushNotificationAndEmail_(origEmail, "✅ Temp Engineer Approved Return — You Are Active Now!",
        coverName + " approved your return. Shift (" + origShiftId + ") and all active tasks are back with you, and (" + tempCode + ") is closed.", "tab-shifts", true, exitId, "Shift_Coverage");

      safeWriteMasterLog_("Emergency_Exit", "Temp Approved Return", "Success", coverName + " handed shift (" + origShiftId + ") back to " + origName, exitId, "Returned & Resumed", "-", "-", "Normal", "Emergency_Exit");
      return { success: true, message: "✅ Shift (" + origShiftId + ") & tasks returned to " + origName + ", and your Temp Shift (" + tempCode + ") is closed!" };
    }
  }
  return { success: false, message: "Return request not found." };
}

function webExtendPartialExitWindow(exitId, newEndTimeStr, coverEmail, coverName) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var exSheet = ss.getSheetByName("Emergency_Exits_Log");
  var data = exSheet.getRange(2, 1, exSheet.getLastRow() - 1, 15).getValues();
  for (var i = 0; i < data.length; i++) {
    if (data[i][0].toString() === exitId) {
      exSheet.getRange(i + 2, 11).setValue(newEndTimeStr);
      pushNotificationAndEmail_(data[i][4].toString(), "⏳ Temporary Coverage Window Extended (" + exitId + ")",
        coverName + " extended waiting coverage for your partial exit until [" + newEndTimeStr + "].", "tab-shifts", true, exitId, "Shift_Coverage");
      return { success: true, message: "✅ Coverage window extended until " + newEndTimeStr + "." };
    }
  }
  return { success: false, message: "Not found." };
}

function webStartTempCoverageForNoShow(pathType, targetEmail, userEmail, userName, delegateActorEmail) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var historySheet = ss.getSheetByName("Shifts_History");
  var delaySheet = ss.getSheetByName("Delayed_Ready_Log");
  if (!delaySheet) {
    delaySheet = ss.insertSheet("Delayed_Ready_Log");
    delaySheet.appendRow(["Delay ID", "Date", "Base Shift", "Delayed Email", "Delayed Name", "Cover Email", "Shift Code", "Delay Mins", "Notes"]);
  }
  var props = PropertiesService.getScriptProperties();
  var now = new Date();
  var todayStr = fmtCairo_(now, "yyyy-MM-dd");
  var actorLabel = formatActorBadge_(userName, userEmail, delegateActorEmail);

  var savedEndMs = props.getProperty("SHIFT_END_MS");
  var curShift = props.getProperty("ACTIVE_SHIFT") || getAutoShift_();

  if ((pathType === "EXTEND_SELF" || pathType === "EXTERNAL_TAKEOVER") && savedEndMs) {
    var shiftEnd = new Date(parseInt(savedEndMs, 10));
    var min15After = new Date(shiftEnd.getTime() + (15 * 60 * 1000));
    if (now < min15After) {
      return { success: false, message: "⏰ 15-Minute Rule: Temp coverage unlocks 15 minutes after shift boundary (" + fmtCairo_(min15After, "hh:mm a") + ")." };
    }
  }

  var targetShift = (pathType === "EXTEND_SELF") ? getNextShiftName_(curShift) : curShift;
  var tempNum = parseInt(props.getProperty("TEMP_CHAIN_COUNT") || "0", 10) + 1;
  var baseId = getNextCodeStartingAt1_(historySheet, 2, "SHF");
  var tempCode = baseId + "-TMP" + tempNum;
  var newEndTime = calculateShiftEndTime_(now, targetShift);

  if (pathType === "HANDOVER_NEXT_TEMP") {
    historySheet.appendRow([now, props.getProperty("ACTIVE_SHIFT_ID"), actorLabel, targetShift, "Temp Handover Out", "Handed over to " + targetEmail, "Closed (Temp)", tempCode]);
    historySheet.appendRow([now, tempCode, targetEmail, targetShift, "Temp Check In", "Received Temp Chain #" + tempNum, "Active", "From: " + actorLabel]);
    props.setProperties({
      "ACTIVE_AGENT": targetEmail,
      "ACTIVE_SHIFT_ID": tempCode,
      "TEMP_CHAIN_COUNT": tempNum.toString()
    });
    pushNotificationAndEmail_(targetEmail, "🔄 Temporary Shift Handed Over (" + tempCode + ")", actorLabel + " handed over Temporary Shift (" + tempCode + ") to you.", "tab-shifts", true, tempCode, "Shift_Coverage");
    return { success: true, message: "✅ Handed over to (" + targetEmail + ") under ID (" + tempCode + ") without handover form!" };
  }

  var initialDelayMins = savedEndMs ? Math.max(15, Math.floor((now.getTime() - parseInt(savedEndMs, 10)) / 60000)) : 15;
  var dlyId = "";
  if (delaySheet && targetEmail) {
    dlyId = getNextCodeStartingAt1_(delaySheet, 1, "DLY");
    delaySheet.appendRow([dlyId, todayStr, targetShift, targetEmail, targetEmail, actorLabel, tempCode, initialDelayMins, pathType + " (Active — Updating upon Handover)"]);
    pushNotificationAndEmail_(targetEmail, "⏳ Delayed Shift Coverage Activated (" + tempCode + ")",
      actorLabel + " started Temporary Coverage (" + tempCode + ") for your (" + targetShift + ") shift after " + initialDelayMins + "+ mins delay.", "tab-shifts", true, tempCode, "Shift_Coverage");
  }

  historySheet.appendRow([now, tempCode, actorLabel, targetShift, "Temp Check In (" + pathType + ")", "No-Show Temp Coverage", "Active", "Delayed: " + (targetEmail || "-")]);
  props.setProperties({
    "ACTIVE_STATUS": "ACTIVE",
    "ACTIVE_AGENT": userEmail,
    "ACTIVE_AGENT_2": "",
    "ACTIVE_SHIFT": targetShift,
    "ACTIVE_SHIFT_ID": tempCode,
    "ACTIVE_SHIFT_START_MS": now.getTime().toString(),
    "ORIGINAL_SHIFT_END_MS": savedEndMs || now.getTime().toString(),
    "SHIFT_END_MS": newEndTime.getTime().toString(),
    "ACTIVE_DELAY_ID": dlyId,
    "TEMP_CHAIN_COUNT": tempNum.toString(),
    "PRIMARY_DELAYED_AGENT": targetEmail || ""
  });

  return { success: true, message: "✅ Temporary Shift (" + tempCode + ") started for (" + targetShift + ")! Total delay & overtime will auto-calculate upon handover." };
}

function webRequestTempAgentLogout(tempEmail, requesterEmail, requesterName, delegateActorEmail) {
  var actorLabel = formatActorBadge_(requesterName, requesterEmail, delegateActorEmail);
  pushNotificationAndEmail_(tempEmail, "🔔 Primary Shift Engineer Arrived — Please Submit Brief & Log Out",
    actorLabel + " arrived for their primary shift. Submit your Handover Brief and close your Temporary Shift.", "tab-shifts", true, "-", "Shift_Coverage");
  return { success: true, message: "✅ Handover & Logout request sent to (" + tempEmail + ")!" };
}

// =============================================================================
// 10. SCHEDULER, LEAVES, KB, DIRECTORY, MEETINGS & RBAC
// =============================================================================
function webSaveRuleV7(payload, actorEmail) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var rSheet = ss.getSheetByName("Schedule_Rules_V7");
  var now = new Date();
  var cfgJson = JSON.stringify(payload.config || {});
  if (payload.ruleCode) {
    var data = rSheet.getRange(2, 1, rSheet.getLastRow() - 1, 7).getValues();
    for (var i = 0; i < data.length; i++) {
      if ((data[i][0] || "").toString().trim() === payload.ruleCode) {
        rSheet.getRange(i + 2, 2, 1, 6).setValues([[payload.ruleName, payload.ruleType, cfgJson, payload.status || "Active", actorEmail, now]]);
        return { success: true, message: "✅ Rule (" + payload.ruleCode + ") updated!" };
      }
    }
  }
  var code = getNextCodeStartingAt1_(rSheet, 1, "RUL");
  rSheet.appendRow([code, payload.ruleName, payload.ruleType, cfgJson, payload.status || "Active", actorEmail, now]);
  return { success: true, message: "✅ Rule (" + code + ") created!" };
}

function webToggleRuleStatusV7(ruleCode, newStatus, actorEmail) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var rSheet = ss.getSheetByName("Schedule_Rules_V7");
  var data = rSheet.getRange(2, 1, rSheet.getLastRow() - 1, 7).getValues();
  for (var i = 0; i < data.length; i++) {
    if ((data[i][0] || "").toString().trim() === ruleCode) { rSheet.getRange(i + 2, 5).setValue(newStatus); return { success: true, message: "✅ Rule (" + ruleCode + ") is now " + newStatus + "." }; }
  }
  return { success: false, message: "Not found." };
}

function webSaveExceptionV7(payload, actorEmail) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var eSheet = ss.getSheetByName("Schedule_Exceptions_V7");
  if (payload.excCode) {
    var data = eSheet.getRange(2, 1, eSheet.getLastRow() - 1, 10).getValues();
    for (var i = 0; i < data.length; i++) {
      if ((data[i][0] || "").toString().trim() === payload.excCode) {
        eSheet.getRange(i + 2, 2, 1, 8).setValues([[payload.empEmail, payload.empName, payload.excType, payload.targetShift || "-", payload.fromDate, payload.toDate || payload.fromDate, payload.reason || "-", payload.status || "Active"]]);
        return { success: true, message: "✅ Exception (" + payload.excCode + ") updated!" };
      }
    }
  }
  var code = getNextCodeStartingAt1_(eSheet, 1, "EXC");
  eSheet.appendRow([code, payload.empEmail, payload.empName, payload.excType, payload.targetShift || "-", payload.fromDate, payload.toDate || payload.fromDate, payload.reason || "-", payload.status || "Active", actorEmail]);
  return { success: true, message: "✅ Exception (" + code + ") created!" };
}

function webToggleExceptionStatusV7(excCode, newStatus, actorEmail) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var eSheet = ss.getSheetByName("Schedule_Exceptions_V7");
  var data = eSheet.getRange(2, 1, eSheet.getLastRow() - 1, 10).getValues();
  for (var i = 0; i < data.length; i++) {
    if ((data[i][0] || "").toString().trim() === excCode) { eSheet.getRange(i + 2, 9).setValue(newStatus); return { success: true, message: "✅ Exception (" + excCode + ") is now " + newStatus + "." }; }
  }
  return { success: false, message: "Not found." };
}

function webGenerateScheduleV7(payload, actorEmail) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var schedSheet = ss.getSheetByName("Shift_Schedule");
  var startDt = new Date(payload.fromDate + "T00:00:00"), endDt = new Date(payload.toDate + "T00:00:00");
  if (isNaN(startDt.getTime()) || isNaN(endDt.getTime()) || endDt < startDt) return { success: false, message: "⚠️ Invalid date range." };
  var selectedEmps = (payload.employees || []).map(function(e) { return e.toLowerCase(); });
  if (selectedEmps.length < 2) return { success: false, message: "⚠️ Select at least 2 operational engineers." };

  var state = JSON.parse(getFullEnterpriseState(actorEmail));
  var activeRules = (state.rulesV7 || []).filter(function(r) { return (payload.ruleCodes || []).indexOf(r.ruleCode) !== -1; });
  var activeExcs = (state.exceptionsV7 || []).filter(function(x) { return (payload.excCodes || []).indexOf(x.excCode) !== -1; });

  var fixedMorningEmail = "", fixedWeekendDays = [5, 6], rotateWeekly = true;
  activeRules.forEach(function(r) {
    var c = r.config || {};
    if (c.fixedMorningEmail) fixedMorningEmail = c.fixedMorningEmail.toLowerCase();
    if (c.weekendOff === "THU_FRI") fixedWeekendDays = [4, 5];
    if (c.weekendOff === "SUN_MON") fixedWeekendDays = [0, 1];
    if (c.rotationMode === "FIXED_SHIFT") rotateWeekly = false;
  });

  var rotPool = selectedEmps.filter(function(e) { return e !== fixedMorningEmail; });
  var dayNames = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];
  var generatedRows = [], dayIndex = 0;

  for (var cur = new Date(startDt.getTime()); cur <= endDt; cur.setDate(cur.getDate() + 1)) {
    var dStr = fmtCairo_(cur, "yyyy-MM-dd");
    var dow = cur.getDay(), dayName = dayNames[dow], weekIdx = Math.floor(dayIndex / 7);
    dayIndex++;
    var ptosToday = [], forcedOvernight = "", forcedMorning = "", forcedNight = "", excludedToday = [];

    activeExcs.forEach(function(ex) {
      if (dStr >= ex.fromDate && dStr <= ex.toDate) {
        var em = ex.empEmail.toLowerCase();
        if (ex.excType.indexOf("Off") !== -1 || ex.excType.indexOf("Leave") !== -1) {
          excludedToday.push(em); ptosToday.push(em + " (" + ex.excCode + ")");
        } else if (ex.excType === "Force Specific Shift") {
          excludedToday.push(em);
          if (ex.targetShift === "Overnight") forcedOvernight = em;
          else if (ex.targetShift === "Morning") forcedMorning = em;
          else if (ex.targetShift === "Night") forcedNight = em;
        }
      }
    });

    var isFixedOffDay = fixedWeekendDays.indexOf(dow) !== -1;
    var mornEng1 = forcedMorning || "-", mornEng2 = "-";
    if (fixedMorningEmail && selectedEmps.indexOf(fixedMorningEmail) !== -1 && excludedToday.indexOf(fixedMorningEmail) === -1) {
      if (isFixedOffDay) ptosToday.push(fixedMorningEmail + " (Weekend Off)");
      else { if (mornEng1 === "-") mornEng1 = fixedMorningEmail; else mornEng2 = fixedMorningEmail; }
    }

    var pLen = rotPool.length, rotated = [];
    for (var k = 0; k < pLen; k++) rotated.push(rotPool[rotateWeekly ? ((k + weekIdx) % pLen) : k]);
    var available = rotated.filter(function(em) { return excludedToday.indexOf(em) === -1; });
    var offSlot = (dow + weekIdx) % Math.max(available.length, 1), activeForShifts = [];
    available.forEach(function(em, i) {
      if (i === offSlot && available.length >= 3 && ptosToday.length < 2) ptosToday.push(em + " (Off)");
      else activeForShifts.push(em);
    });

    var onEng1 = forcedOvernight || (activeForShifts.shift() || "-");
    var nightEng1 = forcedNight || (activeForShifts.shift() || "-");
    if (!isFixedOffDay && activeForShifts.length > 0) {
      if (mornEng1 === "-") mornEng1 = activeForShifts.shift(); else if (mornEng2 === "-") mornEng2 = activeForShifts.shift();
    } else if (isFixedOffDay && activeForShifts.length > 0) ptosToday.push(activeForShifts.shift() + " (Off)");

    var noteStr = "Generated (" + (payload.ruleCodes || []).join(",") + ")";
    generatedRows.push([dStr, dayName, "Overnight", onEng1, "-", ptosToday[0] || "-", ptosToday[1] || "-", noteStr, "Pending Manager Approval", actorEmail]);
    generatedRows.push([dStr, dayName, "Morning", mornEng1, mornEng2, ptosToday[0] || "-", ptosToday[1] || "-", noteStr, "Pending Manager Approval", actorEmail]);
    generatedRows.push([dStr, dayName, "Night", nightEng1, "-", ptosToday[0] || "-", ptosToday[1] || "-", noteStr, "Pending Manager Approval", actorEmail]);
  }

  if (generatedRows.length > 0) schedSheet.getRange(schedSheet.getLastRow() + 1, 1, generatedRows.length, 10).setValues(generatedRows);
  pushNotificationAndEmail_("ALL_TEAM", "📅 New Shift Schedule Generated (" + payload.fromDate + " ➔ " + payload.toDate + ")",
    actorEmail + " generated a new shift schedule awaiting Manager approval.", "tab-schedule", false, "-", "Schedule_Leave");
  return { success: true, message: "✅ Generated " + generatedRows.length + " shift rows!" };
}

function webAddManualShiftRow(payload, actorEmail) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var schedSheet = ss.getSheetByName("Shift_Schedule");
  var dayNames = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];
  var dObj = new Date(payload.date + "T00:00:00");
  var dayName = !isNaN(dObj.getTime()) ? dayNames[dObj.getDay()] : "-";
  var shifts = [
    { name: "Overnight", e1: payload.onEng1 || "-", e2: payload.onEng2 || "-" },
    { name: "Morning",   e1: payload.mornEng1 || "-", e2: payload.mornEng2 || "-" },
    { name: "Night",     e1: payload.nightEng1 || "-", e2: payload.nightEng2 || "-" }
  ];
  var rows = shifts.map(function(s) { return [payload.date, dayName, s.name, s.e1, s.e2, payload.pto1 || "-", payload.pto2 || "-", payload.notes || "Manual", "Pending Manager Approval", actorEmail]; });
  schedSheet.getRange(schedSheet.getLastRow() + 1, 1, 3, 10).setValues(rows);
  return { success: true, message: "✅ Added 3 shifts for " + payload.date + "!" };
}

function webApproveAllPendingSchedules(managerEmail) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var schedSheet = ss.getSheetByName("Shift_Schedule");
  var data = schedSheet.getRange(2, 1, schedSheet.getLastRow() - 1, 10).getValues();
  var cnt = 0;
  for (var i = 0; i < data.length; i++) {
    if ((data[i][8] || "").toString() === "Pending Manager Approval") {
      schedSheet.getRange(i + 2, 9, 1, 2).setValues([["Published", managerEmail + " (Approved)"]]);
      cnt++;
    }
  }
  pushNotificationAndEmail_("ALL_TEAM", "✅ Shift Schedule Published", "Manager (" + managerEmail + ") approved & published " + cnt + " shift entries.", "tab-schedule", false, "-", "Schedule_Leave");
  return { success: true, message: "✅ Approved & published " + cnt + " schedule entries!" };
}

function webCreateSplitShift(payload, actorEmail, actorName) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var spSheet = ss.getSheetByName("Split_Shifts_Schedule");
  var splitId = getNextCodeStartingAt1_(spSheet, 1, "SPL");
  spSheet.appendRow([splitId, new Date(), payload.shiftDate, payload.baseShift, payload.origEmail, payload.origName, payload.reason, payload.t1Email, payload.t1Name, payload.t1Window, "Pending Approval", payload.t2Email || "-", payload.t2Name || "-", payload.t2Window || "-", payload.t2Email ? "Pending Approval" : "N/A", "Pending Engineers Approval", payload.t3Email || "-", payload.t3Name || "-", payload.t3Window || "-", payload.t3Email ? "Pending Approval" : "N/A"]);
  var targets = [payload.t1Email]; if (payload.t2Email) targets.push(payload.t2Email); if (payload.t3Email) targets.push(payload.t3Email);
  pushNotificationAndEmail_(targets, "🔀 Split Shift Request (" + splitId + ")", actorName + " assigned you to cover a Split Shift on " + payload.shiftDate + ".", "tab-shifts", true, splitId, "Shift_Coverage");
  return { success: true, message: "✅ Split Shift (" + splitId + ") created!" };
}

function webRespondSplitShift(splitId, approveFlag, responderEmail) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var spSheet = ss.getSheetByName("Split_Shifts_Schedule");
  var data = spSheet.getRange(2, 1, spSheet.getLastRow() - 1, 20).getValues();
  var rLower = responderEmail.toLowerCase();
  for (var i = 0; i < data.length; i++) {
    if (data[i][0].toString() === splitId) {
      var r = i + 2, newSt = approveFlag ? "Approved" : "Rejected";
      if (data[i][7].toString().toLowerCase() === rLower) spSheet.getRange(r, 11).setValue(newSt);
      if (data[i][11].toString().toLowerCase() === rLower) spSheet.getRange(r, 15).setValue(newSt);
      if (data[i][16].toString().toLowerCase() === rLower) spSheet.getRange(r, 20).setValue(newSt);
      var row = spSheet.getRange(r, 1, 1, 20).getValues()[0];
      if (row[10] === "Rejected" || row[14] === "Rejected" || row[19] === "Rejected") spSheet.getRange(r, 16).setValue("Rejected");
      else if (row[10] === "Approved" && (row[14] === "Approved" || row[14] === "N/A") && (row[19] === "Approved" || row[19] === "N/A")) spSheet.getRange(r, 16).setValue("Waiting Manager Approval");
      return { success: true, message: "✅ Response (" + newSt + ") saved!" };
    }
  }
  return { success: false, message: "Not found." };
}

function webApproveSplitShiftManager(splitId, approveFlag, managerEmail) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var spSheet = ss.getSheetByName("Split_Shifts_Schedule");
  var data = spSheet.getRange(2, 1, spSheet.getLastRow() - 1, 20).getValues();
  for (var i = 0; i < data.length; i++) {
    if (data[i][0].toString() === splitId) {
      spSheet.getRange(i + 2, 16).setValue(approveFlag ? "Approved & Applied to Schedule" : "Rejected by Manager");
      return { success: true, message: approveFlag ? "✅ Approved!" : "❌ Rejected." };
    }
  }
  return { success: false, message: "Not found." };
}

function webSubmitScheduleOrLeaveRequest(payload, reqEmail, reqName) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var reqSheet = ss.getSheetByName("Schedule_Requests");
  var fromDt = new Date(payload.fromDate + "T00:00:00"), toDt = new Date((payload.toDate || payload.fromDate) + "T00:00:00");
  if (isNaN(fromDt.getTime()) || toDt < fromDt) return { success: false, message: "⚠️ Invalid date range." };
  var todayZero = new Date(); todayZero.setHours(0, 0, 0, 0);
  var diffDays = Math.ceil((fromDt - todayZero) / 86400000);
  if (payload.requestType === "Annual Leave" && diffDays < 7) return { success: false, message: "⛔ Annual Leave must be submitted at least 7 days in advance." };
  if (payload.requestType === "Sick Leave" && diffDays < 1) return { success: false, message: "⛔ Sick Leave must be submitted at least 1 day in advance." };

  var st = JSON.parse(getFullEnterpriseState(reqEmail));
  var reqId = getNextCodeStartingAt1_(reqSheet, 1, "REQ");
  var ownerEm = st.scheduleOwner ? st.scheduleOwner.email : reqEmail;
  reqSheet.appendRow([reqId, new Date(), reqEmail, reqName, payload.requestType, payload.fromDate, payload.toDate || payload.fromDate, payload.fromDate + " to " + (payload.toDate || payload.fromDate), payload.reason, ownerEm, st.managerUser ? st.managerUser.email : reqEmail, "With Schedule Owner", "[]"]);
  pushNotificationAndEmail_(ownerEm, "🌴 New Leave Request (" + reqId + ")", reqName + " requested " + payload.requestType + " (" + payload.fromDate + " ➔ " + (payload.toDate || payload.fromDate) + ").", "tab-schedule", true, reqId, "Schedule_Leave");
  return { success: true, message: "✅ Leave Request (" + reqId + ") submitted!" };
}

function webAdvanceRequestWorkflow(requestId, actionType, note, actorEmail, actorName) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var reqSheet = ss.getSheetByName("Schedule_Requests");
  var data = reqSheet.getRange(2, 1, reqSheet.getLastRow() - 1, 13).getValues();
  for (var i = 0; i < data.length; i++) {
    if (data[i][0].toString() === requestId) {
      var reqOwnerEmail = data[i][2].toString();
      var nextSt = actionType === "OWNER_SEND_APPROVAL" ? "Waiting for Approve" : (actionType === "MANAGER_APPROVE" ? "Approved" : "Declined");
      reqSheet.getRange(i + 2, 12).setValue(nextSt);
      if (actionType === "OWNER_SEND_APPROVAL") {
        pushNotificationAndEmail_("MANAGEMENT", "📋 Leave Request Ready for Manager Verdict (" + requestId + ")",
          "Schedule Owner (" + actorName + ") routed " + data[i][3] + "'s " + data[i][4] + " request (" + requestId + ") to Management Hub.", "tab-management", true, requestId, "Management_Audit");
      }
      pushNotificationAndEmail_(reqOwnerEmail, "🌴 Manager Update on Leave Request (" + requestId + ")",
        "Your " + data[i][4] + " request (" + requestId + ") was marked [" + nextSt + "] by " + actorName + (note ? " — Note: " + note : ""), "tab-schedule", true, requestId, "Schedule_Leave");
      return { success: true, message: "✅ Request " + requestId + " ➔ " + nextSt };
    }
  }
  return { success: false, message: "Not found." };
}

function webBulkToggleDirectory(itemsList, newStatus, actorEmail) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var provSheet = ss.getSheetByName("Providers_Directory"), brandSheet = ss.getSheetByName("Brands_Directory");
  var pData = provSheet && provSheet.getLastRow() > 1 ? provSheet.getRange(2, 1, provSheet.getLastRow() - 1, 4).getValues() : [];
  var bData = brandSheet && brandSheet.getLastRow() > 1 ? brandSheet.getRange(2, 1, brandSheet.getLastRow() - 1, 5).getValues() : [];
  var count = 0;
  itemsList.forEach(function(id) {
    if (id.indexOf("PRV-") === 0) { for (var i = 0; i < pData.length; i++) { if (pData[i][0].toString().trim() === id) { provSheet.getRange(i + 2, 4).setValue(newStatus); count++; break; } } }
    else if (id.indexOf("BRD-") === 0) { for (var j = 0; j < bData.length; j++) { if (bData[j][0].toString().trim() === id) { brandSheet.getRange(j + 2, 5).setValue(newStatus); count++; break; } } }
  });
  return { success: true, message: "✅ Updated " + count + " directory items to [" + newStatus + "]!" };
}

function webBulkUpdateUsers(emailsList, actionType, templatePermissions, actorEmail) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var usersSheet = ss.getSheetByName("Users_Access");
  var data = usersSheet.getRange(2, 1, usersSheet.getLastRow() - 1, 9).getValues();
  var targets = emailsList.map(function(e) { return e.toLowerCase(); }), cnt = 0;
  for (var i = 0; i < data.length; i++) {
    var em = (data[i][2] || "").toString().trim().toLowerCase();
    if (targets.indexOf(em) !== -1) {
      var r = i + 2;
      if (actionType === "ACTIVATE") usersSheet.getRange(r, 9).setValue("Active");
      else if (actionType === "SUSPEND") usersSheet.getRange(r, 9).setValue("Suspended");
      else if (actionType === "APPLY_PERMS" && templatePermissions) usersSheet.getRange(r, 7).setValue(JSON.stringify(templatePermissions));
      cnt++;
    }
  }
  return { success: true, message: "✅ Bulk action [" + actionType + "] applied to " + cnt + " users!" };
}

function webBulkCommentMasterLogs(logIdsList, adminComment, actorEmail) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var logSheet = ss.getSheetByName("Master_System_Log");
  var data = logSheet.getRange(2, 1, logSheet.getLastRow() - 1, 2).getValues();
  var cnt = 0;
  for (var i = 0; i < data.length; i++) {
    if (logIdsList.indexOf((data[i][1] || "").toString().trim()) !== -1) { logSheet.getRange(i + 2, 13).setValue("[" + actorEmail + "]: " + adminComment); cnt++; }
  }
  return { success: true, message: "✅ Added audit comment to " + cnt + " log entries!" };
}

function webSaveBrand(payload, actorEmail) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var brandSheet = ss.getSheetByName("Brands_Directory");
  brandSheet.appendRow([getNextCodeStartingAt1_(brandSheet, 1, "BRD"), payload.country, payload.name, payload.category || "Telecom", payload.status || "Active"]);
  pushNotificationAndEmail_("ALL_TEAM", "🏷️ New Brand Added (" + payload.name + ")", actorEmail + " added new brand [" + payload.name + "] (" + payload.country + ").", "tab-knowledge", false, "-", "Knowledge_Directory");
  return { success: true, message: "✅ Brand added!" };
}

function webSaveProvider(payload, actorEmail) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var provSheet = ss.getSheetByName("Providers_Directory");
  provSheet.appendRow([getNextCodeStartingAt1_(provSheet, 1, "PRV"), payload.country, payload.name, payload.status || "Active", payload.method, payload.link || "-", payload.phones || "-", payload.email || "-", payload.notes || "-"]);
  pushNotificationAndEmail_("ALL_TEAM", "🔌 New Provider Added (" + payload.name + ")", actorEmail + " added provider [" + payload.name + "] (" + payload.country + ").", "tab-knowledge", false, "-", "Knowledge_Directory");
  return { success: true, message: "✅ Provider added!" };
}

function webSaveChannel(payload, actorEmail) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var chSheet = ss.getSheetByName("Comms_Channels");
  var prefix = payload.platform === "WhatsApp" ? "WA" : "SLK";
  chSheet.appendRow([getNextCodeStartingAt1_(chSheet, 1, prefix), payload.platform, payload.name, payload.link || "-", payload.usage || "-"]);
  pushNotificationAndEmail_("ALL_TEAM", "💬 New Communication Channel Added (" + payload.name + ")", actorEmail + " added " + payload.platform + " channel [" + payload.name + "].", "tab-knowledge", false, "-", "Knowledge_Directory");
  return { success: true, message: "✅ Channel added!" };
}

function webCreateExternalTicket(payload, userEmail, userName) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var extSheet = ss.getSheetByName("External_Tickets");
  var props = PropertiesService.getScriptProperties();
  var curShift = props.getProperty("ACTIVE_SHIFT") || getAutoShift_();
  var extId = getNextCodeStartingAt1_(extSheet, 1, "EXT");
  extSheet.appendRow([extId, new Date(), userName, userEmail, payload.department || "Product", payload.title, payload.description, payload.priority || "High", payload.slaHours || "4 Hours", curShift, "Unassigned", "Open - On " + curShift, "-", "[]"]);
  return { success: true, message: "✅ Ticket " + extId + " opened!" };
}

function webManageExternalTicket(extId, action, assignedShifts, assignedAgents, comment, actorEmail, actorName) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var extSheet = ss.getSheetByName("External_Tickets");
  var data = extSheet.getRange(2, 1, extSheet.getLastRow() - 1, 14).getValues();
  for (var i = 0; i < data.length; i++) {
    if (data[i][0].toString() === extId) {
      var r = i + 2;
      if (action === "DISTRIBUTE") { extSheet.getRange(r, 10, 1, 3).setValues([[assignedShifts, assignedAgents || "Shift Team", "In Progress (" + assignedShifts + ")"]]); return { success: true, message: "✅ Distributed!" }; }
      if (action === "RESOLVE_TO_REQUESTER") { extSheet.getRange(r, 12, 1, 2).setValues([["Pending Requester Closure", comment]]); return { success: true, message: "✅ Returned to requester!" }; }
      if (action === "REQUESTER_CLOSE") { extSheet.getRange(r, 12).setValue("Closed & Confirmed"); return { success: true, message: "✅ Closed!" }; }
    }
  }
  return { success: false, message: "Not found." };
}

function webSaveGuidelineArticle(payload, actorEmail, actorName) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var kbSheet = ss.getSheetByName("Knowledge_Guidelines");
  var now = new Date(), nowStr = fmtCairo_(now, "MM/dd/yyyy hh:mm a");
  if (payload.articleId) {
    var data = kbSheet.getRange(2, 1, kbSheet.getLastRow() - 1, 14).getValues();
    for (var i = 0; i < data.length; i++) {
      if (data[i][0].toString().trim() === payload.articleId) {
        var r = i + 2, hist = []; try { hist = JSON.parse((data[i][6] || "[]").toString()); } catch (e) {}
        hist.push({ at: nowStr, by: actorName, action: "Updated (" + (payload.reason || "Update") + ")", before: data[i][2], after: payload.title });
        kbSheet.getRange(r, 2, 1, 6).setValues([[payload.category, payload.title, payload.content, now, actorName, JSON.stringify(hist)]]);
        pushNotificationAndEmail_("ALL_TEAM", "✏️ Knowledge Updated (" + payload.articleId + ")", actorName + " updated [" + payload.title + "].", "tab-knowledge", false, payload.articleId, "Knowledge_Directory");
        return { success: true, message: "✅ Updated & team notified!" };
      }
    }
  }
  var prefix = payload.itemType === "Template" ? "TPL" : (payload.itemType === "Guideline" ? "GDL" : "SOP");
  var newId = getNextCodeStartingAt1_(kbSheet, 1, prefix);
  var initHist = JSON.stringify([{ at: nowStr, by: actorName, action: "Created (Pending Review)", before: "-", after: payload.title }]);
  kbSheet.appendRow([newId, payload.category || "Fintech", payload.title, payload.content, now, actorName, initHist, "Pending Review", "-", payload.itemType || "SOP", payload.country || "Egypt", payload.subCategory || "General", payload.templateText || "-", "-"]);
  return { success: true, message: "✅ Saved (" + newId + ") as Pending Review!" };
}

function webMarkGuidelineReviewed(articleId, actorEmail, actorName) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var kbSheet = ss.getSheetByName("Knowledge_Guidelines");
  var nowStr = fmtCairo_(new Date(), "MM/dd/yyyy hh:mm a");
  var data = kbSheet.getRange(2, 1, kbSheet.getLastRow() - 1, 14).getValues();
  for (var i = 0; i < data.length; i++) {
    if (data[i][0].toString().trim() === articleId) {
      var r = i + 2;
      kbSheet.getRange(r, 8, 1, 2).setValues([["Reviewed", actorName + " (" + nowStr + ")"]]);
      pushNotificationAndEmail_("ALL_TEAM", "📚 New Knowledge Added (" + articleId + ")", actorName + " published new knowledge item: [" + data[i][2] + "].", "tab-knowledge", false, articleId, "Knowledge_Directory");
      return { success: true, message: "✅ " + articleId + " marked as Reviewed & published!" };
    }
  }
  return { success: false, message: "Not found." };
}

function webStopGuidelineItem(articleId, stopReason, actorEmail, actorName) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var kbSheet = ss.getSheetByName("Knowledge_Guidelines");
  var data = kbSheet.getRange(2, 1, kbSheet.getLastRow() - 1, 14).getValues();
  for (var i = 0; i < data.length; i++) {
    if (data[i][0].toString().trim() === articleId) { kbSheet.getRange(i + 2, 14).setValue("NO LONGER HANDLED: " + stopReason); return { success: true, message: "🚫 Marked as No Longer Handled!" }; }
  }
  return { success: false, message: "Not found." };
}

function webExportKbCsvTemplate() {
  var csv = '"Item_Type (SOP/Guideline/Template)","Country (Egypt/Morocco/Both)","Department","Sub_Category","Title","Steps_Or_Content","Escalation_Template_Text"\n"SOP","Egypt","Fintech","General","Sample SOP","1. Step one","Dear Team..."';
  return { success: true, csvContent: csv, fileName: "MaxAB_Knowledge_Template_V9.csv" };
}

function webBulkImportKbCsv(rows, actorEmail, actorName) {
  var count = 0;
  (rows || []).forEach(function(r) { if (r.title) { webSaveGuidelineArticle({ itemType: r.itemType, country: r.country, category: r.department, subCategory: r.subCategory, title: r.title, content: r.content, templateText: r.templateText }, actorEmail, actorName); count++; } });
  return { success: true, message: "✅ Imported " + count + " items into Knowledge Base!" };
}

function webSubmitDocRequest(payload, reqEmail, reqName) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var docSheet = ss.getSheetByName("Doc_Requests");
  var docId = getNextCodeStartingAt1_(docSheet, 1, "DOC");
  docSheet.appendRow([docId, new Date(), reqEmail, reqName, payload.requestKind, payload.targetGuideline || "New Topic", payload.details, "Team", "-", "Normal", "24 Hours", "Assigned to Doc Owner", "-", "[]"]);
  return { success: true, message: "✅ Request " + docId + " submitted!" };
}

function webAdvanceDocRequest(docReqId, action, note, meetingDate, meetingTime, actorEmail, actorName) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var docSheet = ss.getSheetByName("Doc_Requests");
  var data = docSheet.getRange(2, 1, docSheet.getLastRow() - 1, 14).getValues();
  for (var i = 0; i < data.length; i++) {
    if (data[i][0].toString() === docReqId) { docSheet.getRange(i + 2, 12).setValue("Documented & Closed"); return { success: true, message: "✅ Updated!" }; }
  }
  return { success: false, message: "Not found." };
}

function webCreateTeamMeeting(payload, actorEmail, actorName) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var mtgSheet = ss.getSheetByName("Team_Meetings");
  var mtId = getNextCodeStartingAt1_(mtgSheet, 1, "MTG");
  mtgSheet.appendRow([mtId, payload.meetingType || "Weekly Sync", payload.title, payload.meetingDate, payload.meetingTime || "14:00", actorName, payload.agenda, "Open for Feedback", "[]", "", new Date()]);
  return { success: true, message: "✅ Meeting (" + mtId + ") created!" };
}

function webSubmitMeetingFeedback(meetingId, feedbackText, actorEmail, actorName, actorRole) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var mtgSheet = ss.getSheetByName("Team_Meetings");
  var nowStr = fmtCairo_(new Date(), "MM/dd/yyyy hh:mm a");
  var data = mtgSheet.getRange(2, 1, mtgSheet.getLastRow() - 1, 11).getValues();
  for (var i = 0; i < data.length; i++) {
    if (data[i][0].toString().trim() === meetingId) {
      var r = i + 2, fbArr = []; try { fbArr = JSON.parse((data[i][8] || "[]").toString()); } catch (e) {}
      fbArr.push({ email: actorEmail.toLowerCase(), name: actorName, role: actorRole, feedback: feedbackText, submittedAt: nowStr });
      mtgSheet.getRange(r, 9).setValue(JSON.stringify(fbArr));
      return { success: true, message: "✅ Feedback saved!" };
    }
  }
  return { success: false, message: "Not found." };
}

function webFinalizeTeamMeeting(meetingId, finalUpdates, actorName) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var mtgSheet = ss.getSheetByName("Team_Meetings");
  var data = mtgSheet.getRange(2, 1, mtgSheet.getLastRow() - 1, 11).getValues();
  for (var i = 0; i < data.length; i++) {
    if (data[i][0].toString().trim() === meetingId) { mtgSheet.getRange(i + 2, 8).setValue("Finalized & Reference"); mtgSheet.getRange(i + 2, 10).setValue(finalUpdates); return { success: true, message: "✅ Finalized!" }; }
  }
  return { success: false, message: "Not found." };
}

function webCreateCourseOrRequest(payload, actorEmail, actorRole) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var crsSheet = ss.getSheetByName("Courses_Catalog");
  var crsId = getNextCodeStartingAt1_(crsSheet, 1, "CRS");
  crsSheet.appendRow([crsId, payload.courseType, payload.title, payload.url || "-", payload.duration || "01:00:00", payload.totalShifts || 10, payload.brief, payload.assignedEmail || "ALL_TEAM", "Active", actorEmail]);
  return { success: true, message: "✅ Submitted!" };
}

function webSaveOwnershipItemV7(payload, actorEmail) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ownSheet = ss.getSheetByName("System_Ownerships");
  var now = new Date();
  var code = payload.ownCode || getNextCodeStartingAt1_(ownSheet, 1, "OWN");
  if (payload.ownCode) {
    var data = ownSheet.getRange(2, 1, ownSheet.getLastRow() - 1, 14).getValues();
    for (var i = 0; i < data.length; i++) {
      if ((data[i][0] || "").toString().trim() === payload.ownCode) {
        ownSheet.getRange(i + 2, 2, 1, 13).setValues([[payload.title, payload.category, payload.primaryEmail, payload.primaryName, payload.backupEmail, payload.backupName, payload.approverRole, payload.reviewFreq, payload.slaPriority, payload.adminOverride, payload.status, payload.details, now]]);
        return { success: true, message: "✅ Ownership (" + code + ") updated!" };
      }
    }
  }
  ownSheet.appendRow([code, payload.title, payload.category, payload.primaryEmail, payload.primaryName, payload.backupEmail, payload.backupName, payload.approverRole, payload.reviewFreq, payload.slaPriority, payload.adminOverride, payload.status || "Active", payload.details, now]);
  return { success: true, message: "✅ Ownership (" + code + ") created!" };
}

function webToggleOwnershipStatusV7(ownCode, newStatus, actorEmail) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ownSheet = ss.getSheetByName("System_Ownerships");
  var data = ownSheet.getRange(2, 1, ownSheet.getLastRow() - 1, 14).getValues();
  for (var i = 0; i < data.length; i++) {
    if ((data[i][0] || "").toString().trim() === ownCode) { ownSheet.getRange(i + 2, 12).setValue(newStatus); return { success: true, message: "✅ Ownership (" + ownCode + ") is now " + newStatus + "." }; }
  }
  return { success: false, message: "Not found." };
}

function webSaveUserAndPermissions(payload, actorEmail) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var usersSheet = ss.getSheetByName("Users_Access");
  if (usersSheet.getLastColumn() < 13) usersSheet.getRange(1, 13).setValue("Team_Name");
  var email = (payload.email || "").toString().trim().toLowerCase();
  if (!email || !payload.fullName) return { success: false, message: "Full Name and Email are required." };
  if (!isMaxabEmail_(email)) {
    return { success: false, message: "⛔ Access Restricted: Only @maxab.io corporate email addresses can be added." };
  }
  var permsJson = JSON.stringify(payload.permissions || {});
  var lastRow = usersSheet.getLastRow();
  var data = lastRow > 1 ? usersSheet.getRange(2, 1, lastRow - 1, 13).getValues() : [];

  for (var i = 0; i < data.length; i++) {
    if ((data[i][2] || "").toString().trim().toLowerCase() === email) {
      var r = i + 2;
      usersSheet.getRange(r, 2).setValue(payload.fullName.trim());
      usersSheet.getRange(r, 5).setValue(payload.jobTitle || "Tech Support Engineer");
      usersSheet.getRange(r, 6).setValue(payload.roleName || "Engineer");
      usersSheet.getRange(r, 7).setValue(permsJson);
      if (payload.accountStatus) usersSheet.getRange(r, 9).setValue(payload.accountStatus);
      usersSheet.getRange(r, 13).setValue(payload.teamName || "Tech Support Team");
      return { success: true, message: "✅ Permissions & Role updated for " + payload.fullName };
    }
  }
  var newId = getNextCodeStartingAt1_(usersSheet, 1, "USR");
  usersSheet.appendRow([newId, payload.fullName.trim(), email, "-", payload.jobTitle || "Tech Support Engineer", payload.roleName || "Engineer", permsJson, "", "Pending Activation", "", "", "MaxAB Tech Support Team", payload.teamName || "Tech Support Team"]);
  pushNotificationAndEmail_(email, "Welcome to Tech Support Team Portal", "Activate your account using your Gmail OTP.", "auth", true, "-", "Auth");
  return { success: true, message: "✅ Engineer " + payload.fullName + " (" + newId + ") created!" };
}

function webUpdateProfileAndAvatar(email, fullName, phone, avatarUrl) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var usersSheet = ss.getSheetByName("Users_Access");
  var data = usersSheet.getRange(2, 1, usersSheet.getLastRow() - 1, 12).getValues();
  for (var i = 0; i < data.length; i++) {
    if ((data[i][2] || "").toString().trim().toLowerCase() === email.toLowerCase()) {
      var r = i + 2;
      if (fullName) usersSheet.getRange(r, 2).setValue(fullName.trim());
      if (phone) usersSheet.getRange(r, 4).setValue(phone.trim());
      if (avatarUrl !== undefined) usersSheet.getRange(r, 11).setValue(avatarUrl);
      return { success: true, message: "✅ Profile updated!" };
    }
  }
  return { success: false, message: "Not found." };
}

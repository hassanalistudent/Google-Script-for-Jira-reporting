/**
 * Jira Fetcher - Normalized data across multiple sheets with duplicate cleanup
 * Uses email mapping from Emp_email_config sheet
 */

// ========== MAIN FUNCTIONS ==========

function fetchAllJiraProjects() {
  Logger.log("🚀 Starting Jira data fetch for all projects...");
  Logger.log("=".repeat(60));
  
  fetchJiraProjectData('Clustox');
  fetchJiraProjectData('SimRebuild');
  fetchJiraProjectData('UA');
  
  cleanAllProjectDuplicates();
  mergeAllProjectData();
  simpleTranspose();
  
  Logger.log("\n✅ All projects data fetch, duplicate cleanup, merge, and transpose completed!");
}

function fetchJiraProjectData(projectName) {
  Logger.log(`\n📊 Processing ${projectName}...`);
  Logger.log("-".repeat(40));
  
  var config = getJiraConfig(projectName);
  if (!config || !config.domain || !config.email || !config.token) {
    Logger.log(`❌ Configuration missing for ${projectName}. Skipping...`);
    return;
  }
  
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  
  var issuesSheet = getOrCreateIssuesSheet(spreadsheet, config.outputPrefix);
  var worklogsSheet = getOrCreateWorklogsSheet(spreadsheet, config.outputPrefix);
  var transitionsSheet = getOrCreateTransitionsSheet(spreadsheet, config.outputPrefix);
  
  var existingIssues = new Set();
  var existingWorklogs = new Set();
  var existingTransitions = new Set();
  
  if (issuesSheet.getLastRow() > 1) {
    var issuesData = issuesSheet.getDataRange().getValues();
    for (var i = 1; i < issuesData.length; i++) {
      existingIssues.add(issuesData[i][0]);
    }
  }
  
  if (worklogsSheet.getLastRow() > 1) {
    var worklogsData = worklogsSheet.getDataRange().getValues();
    for (var i = 1; i < worklogsData.length; i++) {
      existingWorklogs.add(worklogsData[i][0] + "|" + worklogsData[i][1] + "|" + worklogsData[i][2]);
    }
  }
  
  if (transitionsSheet.getLastRow() > 1) {
    var transitionsData = transitionsSheet.getDataRange().getValues();
    for (var i = 1; i < transitionsData.length; i++) {
      existingTransitions.add(transitionsData[i][0] + "|" + transitionsData[i][1] + "|" + transitionsData[i][2]);
    }
  }
  
  var maxExistingDate = getMaxWorklogDateFromSheet(worklogsSheet);
  var fetchRange = calculateDateRangeToFetch(maxExistingDate);
  
  if (!fetchRange.needsFetch) {
    Logger.log(`✅ ${projectName} data is up to date. No fetch needed.`);
    return;
  }
  
  Logger.log(`\n🚀 Fetching ${projectName} data: ${fetchRange.reason}`);
  Logger.log(`   Range: ${fetchRange.startDate} to ${fetchRange.endDate}`);
  
  fetchAndProcessIssues(config, fetchRange.startDate, fetchRange.endDate, 
    issuesSheet, worklogsSheet, transitionsSheet, 
    existingIssues, existingWorklogs, existingTransitions);
  
  cleanProjectDuplicates(projectName);
  
  Logger.log(`✅ ${projectName} data fetch completed!`);
}

// ========== SHEET INITIALIZATION ==========

function getOrCreateIssuesSheet(spreadsheet, prefix) {
  var headers = [
    "Issue Key", "Project", "Issue Type", "Squad", "Assignee", "Assignee Email", "Story Points",
    "Created", "Resolved", "Current Status", "Status Category",
    "First Assigned Date", "First In Progress Date", "First Done Date"
  ];
  return getOrCreateSheet(spreadsheet, `${prefix}_Issues`, headers);
}

function getOrCreateWorklogsSheet(spreadsheet, prefix) {
  var headers = [
    "Issue Key", "Date", "Time Spent (seconds)", "Time in Hours", "Author", "Author Email", "Current Status"
  ];
  return getOrCreateSheet(spreadsheet, `${prefix}_Worklogs`, headers);
}

function getOrCreateTransitionsSheet(spreadsheet, prefix) {
  var headers = [
    "Issue Key", "Status", "Entered At", "Exited At", "Duration (hours)", "Sequence"
  ];
  return getOrCreateSheet(spreadsheet, `${prefix}_Transitions`, headers);
}

// ========== FETCH FULL ISSUE DATA ==========

function fetchFullIssueData(issueKey, config, startDate, endDate) {
  var headers = getJiraHeaders(config);
  var worklogs = [];
  var currentStatus = "";
  var statusHistory = {
    firstAssignedDate: null,
    firstInProgressDate: null,
    firstDoneDate: null,
    statusDurations: []
  };
  
  var utcStartDate = new Date(Date.UTC(
    startDate.getUTCFullYear(), startDate.getUTCMonth(), startDate.getUTCDate(), 0, 0, 0
  ));
  var utcEndDate = new Date(Date.UTC(
    endDate.getUTCFullYear(), endDate.getUTCMonth(), endDate.getUTCDate(), 23, 59, 59, 999
  ));
  
  var issueUrl = config.domain + "/rest/api/3/issue/" + issueKey + "?expand=changelog";
  
  try {
    var response = UrlFetchApp.fetch(issueUrl, {
      method: "get", headers: headers, muteHttpExceptions: true, timeout: 30000
    });
    
    if (response.getResponseCode() !== 200) {
      return { worklogs: worklogs, currentStatus: currentStatus, statusHistory: statusHistory };
    }
    
    var issueData = JSON.parse(response.getContentText());
    currentStatus = issueData.fields?.status?.name || "";
    var issueCreatedDate = issueData.fields?.created || null;
    
    // Process changelog for status history
    if (issueData.changelog && issueData.changelog.histories) {
      var histories = issueData.changelog.histories;
      histories.sort(function(a, b) { return new Date(a.created) - new Date(b.created); });
      
      var statusChanges = [];
      for (var i = 0; i < histories.length; i++) {
        var history = histories[i];
        for (var j = 0; j < history.items.length; j++) {
          if (history.items[j].field === "status") {
            statusChanges.push({
              date: history.created,
              from: history.items[j].fromString || "",
              to: history.items[j].toString || "",
              author: history.author?.displayName || ""
            });
          }
        }
      }
      
      var statusTimeline = [];
      
      if (statusChanges.length > 0) {
        var initialStatus = statusChanges[0].from;
        if (initialStatus && issueCreatedDate) {
          statusTimeline.push({
            status: initialStatus,
            enteredAt: issueCreatedDate,
            exitedAt: statusChanges[0].date,
            author: ""
          });
        }
        
        for (var i = 0; i < statusChanges.length; i++) {
          var change = statusChanges[i];
          var nextDate = (i < statusChanges.length - 1) ? statusChanges[i + 1].date : null;
          statusTimeline.push({
            status: change.to,
            enteredAt: change.date,
            exitedAt: nextDate,
            author: change.author
          });
          
          var toStatus = change.to.toLowerCase();
          if ((toStatus === "in progress" || toStatus.includes("in progress")) && !statusHistory.firstInProgressDate) {
            statusHistory.firstInProgressDate = formatDateField(change.date);
          }
          if ((toStatus === "done" || toStatus === "closed" || toStatus === "resolved") && !statusHistory.firstDoneDate) {
            statusHistory.firstDoneDate = formatDateField(change.date);
          }
        }
      } else if (issueCreatedDate && currentStatus) {
        statusTimeline.push({
          status: currentStatus,
          enteredAt: issueCreatedDate,
          exitedAt: null,
          author: ""
        });
        
        var currentStatusLower = currentStatus.toLowerCase();
        if ((currentStatusLower === "in progress" || currentStatusLower.includes("in progress")) && !statusHistory.firstInProgressDate) {
          statusHistory.firstInProgressDate = formatDateField(issueCreatedDate);
        }
        if ((currentStatusLower === "done" || currentStatusLower === "closed" || currentStatusLower === "resolved") && !statusHistory.firstDoneDate) {
          statusHistory.firstDoneDate = formatDateField(issueCreatedDate);
        }
      }
      
      // Track first assigned date
      var earliestAssigneeDate = null;
      for (var i = 0; i < histories.length; i++) {
        var history = histories[i];
        for (var j = 0; j < history.items.length; j++) {
          if (history.items[j].field === "assignee" && history.items[j].toString) {
            if (!earliestAssigneeDate || new Date(history.created) < new Date(earliestAssigneeDate)) {
              earliestAssigneeDate = history.created;
            }
          }
        }
      }
      
      if (earliestAssigneeDate) {
        statusHistory.firstAssignedDate = formatDateField(earliestAssigneeDate);
      }
      
      for (var i = 0; i < statusTimeline.length; i++) {
        var entry = statusTimeline[i];
        var durationHours = null;
        if (entry.exitedAt) {
          durationHours = ((new Date(entry.exitedAt) - new Date(entry.enteredAt)) / (1000 * 60 * 60)).toFixed(2);
        }
        statusHistory.statusDurations.push({
          status: entry.status,
          enteredAt: entry.enteredAt,
          exitedAt: entry.exitedAt || null,
          durationHours: durationHours,
          author: entry.author,
          sequence: i + 1
        });
      }
    }
    
    if (!statusHistory.firstAssignedDate && issueData.fields.assignee) {
      statusHistory.firstAssignedDate = formatDateField(issueData.fields.created);
    }
    
    // Fetch worklogs
    var nextPageToken = null;
    var hasMorePages = true;
    
    while (hasMorePages) {
      var wlUrl = config.domain + "/rest/api/3/issue/" + issueKey + "/worklog?maxResults=100";
      if (nextPageToken) wlUrl += "&nextPageToken=" + encodeURIComponent(nextPageToken);
      
      var wlResponse = UrlFetchApp.fetch(wlUrl, {
        method: "get", headers: headers, muteHttpExceptions: true, timeout: 30000
      });
      
      if (wlResponse.getResponseCode() !== 200) break;
      
      var wlData = JSON.parse(wlResponse.getContentText());
      var batchWorklogs = wlData.worklogs || [];
      
      var filteredBatch = batchWorklogs.filter(function(wl) {
        if (!wl.started) return false;
        var wlDate = parseDateUTC(wl.started);
        if (!wlDate) return false;
        var wlTime = Date.UTC(wlDate.getUTCFullYear(), wlDate.getUTCMonth(), wlDate.getUTCDate());
        return wlTime >= utcStartDate.getTime() && wlTime <= utcEndDate.getTime();
      });
      
      worklogs = worklogs.concat(filteredBatch);
      
      if (wlData.isLast || !wlData.nextPageToken) {
        hasMorePages = false;
      } else {
        nextPageToken = wlData.nextPageToken;
        Utilities.sleep(500);
      }
    }
    
  } catch (e) {
    Logger.log(`Error fetching ${issueKey}: ${e.toString()}`);
  }
  
  return { worklogs: worklogs, currentStatus: currentStatus, statusHistory: statusHistory };
}

// ========== FORMATTING FUNCTIONS (USING EMAIL MAPPING) ==========

function formatDateField(dateString) {
  if (!dateString) return null;
  var match = dateString.match(/(\d{4}-\d{2}-\d{2})/);
  return match ? match[1] : null;
}

function formatIssueRow(issue, statusHistory, config) {
  var f = issue.fields || {};
  var assignee = f.assignee?.displayName || "";
  
  // Use email mapping from utils instead of API
  var assigneeEmail = getEmailFromMapping(assignee);
  
  var squad = "";
  if (config.name === 'SimRebuild' && config.hasSquadField && config.squadFieldId) {
    var squadRaw = f[config.squadFieldId];
    squad = (squadRaw && typeof squadRaw === 'object' && squadRaw.value) ? squadRaw.value : "";
  } else {
    squad = getSquadFromAssignee(assignee);
  }
  
  var storyPoints = f.customfield_10016 || "";
  
  return [
    issue.key,
    f.project?.name || "",
    f.issuetype?.name || "",
    squad,
    assignee,
    assigneeEmail,
    storyPoints,
    formatDateField(f.created),
    formatDateField(f.resolutiondate),
    f.status?.name || "",
    f.status?.statusCategory?.name || "",
    statusHistory.firstAssignedDate,
    statusHistory.firstInProgressDate,
    statusHistory.firstDoneDate
  ];
}

function formatWorklogRow(issueKey, worklog, currentStatus) {
  var timeSpentSeconds = worklog.timeSpentSeconds || 0;
  var timeInHours = (timeSpentSeconds / 3600).toFixed(2);
  var author = worklog.author?.displayName || "";
  
  // Use email mapping from utils instead of API
  var authorEmail = getEmailFromMapping(author);
  
  return [
    issueKey,
    worklog.started || "",
    timeSpentSeconds,
    timeInHours,
    author,
    authorEmail,
    currentStatus
  ];
}

function formatTransitionRow(issueKey, statusEntry) {
  return [
    issueKey,
    statusEntry.status,
    statusEntry.enteredAt,
    statusEntry.exitedAt || "",
    statusEntry.durationHours || "",
    statusEntry.sequence || ""
  ];
}

// ========== FETCH AND PROCESS ISSUES ==========

function fetchAndProcessIssues(config, startDate, endDate, 
  issuesSheet, worklogsSheet, transitionsSheet,
  existingIssues, existingWorklogs, existingTransitions) {
  
  var headers = getJiraHeaders(config);
  var maxResults = 15;
  var nextPageToken = null;
  var pageCount = 0;
  
  var issuesBatch = [];
  var worklogsBatch = [];
  var transitionsBatch = [];
  
  var startDateObj = parseDateUTC(startDate);
  var endDateObj = parseDateUTC(endDate);
  endDateObj.setUTCHours(23, 59, 59, 999);
  
  var jql;
  if (config.name === 'SimRebuild') {
    jql = `project = "Sim Rebuild" AND worklogDate >= "${startDate}" AND worklogDate <= "${endDate}" ORDER BY key`;
    Logger.log(`   Project filter: Sim Rebuild`);
  } else if (config.name === 'UA') {
    jql = `project = "UA Resilient Scholars Portal" AND worklogDate >= "${startDate}" AND worklogDate <= "${endDate}" ORDER BY key`;
    Logger.log(`   Project filter: URSP`);
  } else {
    jql = `worklogDate >= "${startDate}" AND worklogDate <= "${endDate}" ORDER BY key`;
    Logger.log(`   No project filter - fetching from ALL projects`);
  }
  
  while (true) {
    try {
      var searchUrl = config.domain + "/rest/api/3/search/jql?jql=" + encodeURIComponent(jql)
        + "&maxResults=" + maxResults
        + "&fields=project,issuetype,created,resolutiondate,status,assignee,customfield_10016";
      
      if (config.hasSquadField && config.squadFieldId) {
        searchUrl += "," + config.squadFieldId;
      }
      
      if (nextPageToken) {
        searchUrl += "&nextPageToken=" + encodeURIComponent(nextPageToken);
      }
      
      Logger.log(`Fetching page ${++pageCount} (${maxResults} issues per page)`);
      
      var response = UrlFetchApp.fetch(searchUrl, { 
        method: "get", headers: headers, muteHttpExceptions: true, timeout: 60000
      });
      
      if (response.getResponseCode() !== 200) {
        throw new Error("HTTP " + response.getResponseCode());
      }
      
      var data = JSON.parse(response.getContentText());
      if (!data.issues || data.issues.length === 0) break;
      
      for (var i = 0; i < data.issues.length; i++) {
        var issue = data.issues[i];
        Logger.log(`Processing ${issue.key}...`);
        
        var issueData = fetchFullIssueData(issue.key, config, startDateObj, endDateObj);
        
        if (!existingIssues.has(issue.key)) {
          var issueRow = formatIssueRow(issue, issueData.statusHistory, config);
          issuesBatch.push(issueRow);
          existingIssues.add(issue.key);
        }
        
        for (var w = 0; w < issueData.worklogs.length; w++) {
          var worklog = issueData.worklogs[w];
          var worklogId = issue.key + "|" + worklog.started + "|" + worklog.timeSpentSeconds;
          if (!existingWorklogs.has(worklogId)) {
            worklogsBatch.push(formatWorklogRow(issue.key, worklog, issueData.currentStatus));
            existingWorklogs.add(worklogId);
          }
        }
        
        for (var t = 0; t < issueData.statusHistory.statusDurations.length; t++) {
          var statusEntry = issueData.statusHistory.statusDurations[t];
          var transitionId = issue.key + "|" + statusEntry.status + "|" + statusEntry.enteredAt;
          if (!existingTransitions.has(transitionId)) {
            transitionsBatch.push(formatTransitionRow(issue.key, statusEntry));
            existingTransitions.add(transitionId);
          }
        }
      }
      
      if (issuesBatch.length >= 50) {
        appendBatchToSheet(issuesSheet, issuesBatch);
        issuesBatch = [];
      }
      if (worklogsBatch.length >= 500) {
        appendBatchToSheet(worklogsSheet, worklogsBatch);
        worklogsBatch = [];
      }
      if (transitionsBatch.length >= 200) {
        appendBatchToSheet(transitionsSheet, transitionsBatch);
        transitionsBatch = [];
      }
      
      if (data.isLast || !data.nextPageToken) break;
      nextPageToken = data.nextPageToken;
      Utilities.sleep(5000);
      
    } catch (e) {
      Logger.log(`Error: ${e.toString()}`);
      break;
    }
  }
  
  if (issuesBatch.length > 0) appendBatchToSheet(issuesSheet, issuesBatch);
  if (worklogsBatch.length > 0) appendBatchToSheet(worklogsSheet, worklogsBatch);
  if (transitionsBatch.length > 0) appendBatchToSheet(transitionsSheet, transitionsBatch);
  
  Logger.log(`✅ Processing complete for ${config.name}`);
}

// ========== HELPER FUNCTIONS ==========

function getMaxWorklogDateFromSheet(sheet) {
  if (sheet.getLastRow() <= 1) return null;
  var data = sheet.getDataRange().getValues();
  var maxDate = null;
  for (var i = 1; i < data.length; i++) {
    var worklogDate = parseDateUTC(data[i][1]);
    if (worklogDate && worklogDate.getFullYear() > 2000) {
      if (maxDate === null || worklogDate > maxDate) maxDate = worklogDate;
    }
  }
  return maxDate;
}

function calculateDateRangeToFetch(maxExistingDate) {
  var today = new Date();
  today.setUTCHours(0, 0, 0, 0);
  var todayStr = formatDateUTC(today);
  
  if (!maxExistingDate) {
    var defaultStart = new Date(today);
    defaultStart.setUTCDate(today.getUTCDate() - 5);
    return {
      needsFetch: true,
      startDate: formatDateUTC(defaultStart),
      endDate: todayStr,
      reason: "No existing data - fetching last 5 days"
    };
  }
  
  var startDate = new Date(maxExistingDate);
  startDate.setUTCDate(startDate.getUTCDate() + 1);
  
  if (startDate > today) {
    return { needsFetch: false, reason: "Data is up to date" };
  }
  
  return {
    needsFetch: true,
    startDate: formatDateUTC(startDate),
    endDate: todayStr,
    reason: "Fetching from last worklog date to today"
  };
}

// ========== DUPLICATE CLEANUP FUNCTIONS ==========

function cleanProjectDuplicates(projectName) {
  Logger.log(`\n🧹 Cleaning duplicates for ${projectName} (keeping latest)...`);
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  
  var issuesSheet = spreadsheet.getSheetByName(`${projectName}_Issues`);
  if (issuesSheet) cleanDuplicateIssuesKeepLatest(issuesSheet, projectName);
  
  var worklogsSheet = spreadsheet.getSheetByName(`${projectName}_Worklogs`);
  if (worklogsSheet) cleanDuplicateWorklogsKeepLatest(worklogsSheet, projectName);
  
  var transitionsSheet = spreadsheet.getSheetByName(`${projectName}_Transitions`);
  if (transitionsSheet) cleanDuplicateTransitionsKeepLatest(transitionsSheet, projectName);
}

function cleanAllProjectDuplicates() {
  Logger.log("\n🧹 Cleaning duplicates for ALL projects (keeping latest)...");
  var projects = ['Clustox', 'SimRebuild', 'UA'];
  for (var i = 0; i < projects.length; i++) {
    cleanProjectDuplicates(projects[i]);
  }
}

// FIXED: Actually keeps the LATEST (most recent) occurrence
function cleanDuplicateIssuesKeepLatest(sheet, projectName) {
  if (sheet.getLastRow() <= 1) return;
  var data = sheet.getDataRange().getValues();
  var seenKeys = {};
  var rowsToDelete = [];
  
  // FIX: Iterate from BOTTOM to TOP
  for (var i = data.length - 1; i >= 1; i--) {
    var issueKey = data[i][0];
    if (seenKeys[issueKey]) {
      rowsToDelete.push(i + 1);
    } else {
      seenKeys[issueKey] = true;
    }
  }
  
  for (var i = 0; i < rowsToDelete.length; i++) {
    sheet.deleteRow(rowsToDelete[i]);
  }
  if (rowsToDelete.length > 0) {
    Logger.log(`   ✅ Removed ${rowsToDelete.length} duplicate issues from ${projectName}_Issues (kept latest occurrence)`);
  }
}

function cleanDuplicateWorklogsKeepLatest(sheet, projectName) {
  if (sheet.getLastRow() <= 1) return;
  var data = sheet.getDataRange().getValues();
  var seenKeys = {};
  var rowsToDelete = [];
  
  // FIX: Iterate from BOTTOM to TOP
  for (var i = data.length - 1; i >= 1; i--) {
    var uniqueId = data[i][0] + "|" + data[i][1] + "|" + data[i][2];
    if (seenKeys[uniqueId]) {
      rowsToDelete.push(i + 1);
    } else {
      seenKeys[uniqueId] = true;
    }
  }
  
  for (var i = 0; i < rowsToDelete.length; i++) {
    sheet.deleteRow(rowsToDelete[i]);
  }
  if (rowsToDelete.length > 0) {
    Logger.log(`   ✅ Removed ${rowsToDelete.length} duplicate worklogs from ${projectName}_Worklogs (kept latest occurrence)`);
  }
}

function cleanDuplicateTransitionsKeepLatest(sheet, projectName) {
  if (sheet.getLastRow() <= 1) return;
  var data = sheet.getDataRange().getValues();
  var seenKeys = {};
  var rowsToDelete = [];
  
  // FIX: Iterate from BOTTOM to TOP
  for (var i = data.length - 1; i >= 1; i--) {
    var uniqueId = data[i][0] + "|" + data[i][1] + "|" + data[i][2];
    if (seenKeys[uniqueId]) {
      rowsToDelete.push(i + 1);
    } else {
      seenKeys[uniqueId] = true;
    }
  }
  
  for (var i = 0; i < rowsToDelete.length; i++) {
    sheet.deleteRow(rowsToDelete[i]);
  }
  if (rowsToDelete.length > 0) {
    Logger.log(`   ✅ Removed ${rowsToDelete.length} duplicate transitions from ${projectName}_Transitions (kept latest occurrence)`);
  }
}
// ========== EMAIL UPDATE FUNCTION ==========

/**
 * Update emails for existing worklogs and issues from mapping sheet
 * Run this after adding new emails to Emp_email_config
 */
function updateEmailsFromMapping() {
  Logger.log("=".repeat(60));
  Logger.log("📧 UPDATING EMAILS FROM MAPPING SHEET");
  Logger.log("=".repeat(60));
  
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var projects = ['Clustox', 'SimRebuild', 'UA'];
  
  for (var p = 0; p < projects.length; p++) {
    var projectName = projects[p];
    
    // Update Issues sheet
    var issuesSheet = spreadsheet.getSheetByName(`${projectName}_Issues`);
    if (issuesSheet && issuesSheet.getLastRow() > 1) {
      var issuesData = issuesSheet.getDataRange().getValues();
      var updatedCount = 0;
      
      for (var i = 1; i < issuesData.length; i++) {
        var assignee = issuesData[i][4];
        var currentEmail = issuesData[i][5];
        var mappedEmail = getEmailFromMapping(assignee);
        
        if (assignee && mappedEmail && currentEmail !== mappedEmail) {
          issuesSheet.getRange(i + 1, 6).setValue(mappedEmail);
          updatedCount++;
        }
      }
      Logger.log(`   ✅ Updated ${updatedCount} emails in ${projectName}_Issues`);
    }
    
    // Update Worklogs sheet
    var worklogsSheet = spreadsheet.getSheetByName(`${projectName}_Worklogs`);
    if (worklogsSheet && worklogsSheet.getLastRow() > 1) {
      var worklogsData = worklogsSheet.getDataRange().getValues();
      var updatedCount = 0;
      
      for (var i = 1; i < worklogsData.length; i++) {
        var author = worklogsData[i][4];
        var currentEmail = worklogsData[i][5];
        var mappedEmail = getEmailFromMapping(author);
        
        if (author && mappedEmail && currentEmail !== mappedEmail) {
          worklogsSheet.getRange(i + 1, 6).setValue(mappedEmail);
          updatedCount++;
        }
      }
      Logger.log(`   ✅ Updated ${updatedCount} emails in ${projectName}_Worklogs`);
    }
  }
  
  Logger.log("\n✅ Email update complete!");
}

// ========== WRAPPER FUNCTIONS ==========

function fetchAndMergeAllProjects() {
  fetchAllJiraProjects();
  Logger.log("✅ All projects fetched and merged successfully!");
  runPostgresDump();
  Logger.log("✅ Allocation and Attendance is fetched");
}

function fetchSingleProjectAndMerge(projectName) {
  fetchSingleProject(projectName);
  cleanProjectDuplicates(projectName);
  mergeAllProjectData();
  simpleTranspose();
  Logger.log(`✅ ${projectName} fetched, duplicates cleaned, data merged, and transposed successfully!`);
}

function fetchSingleProject(projectName) {
  if (projectName !== 'Clustox' && projectName !== 'SimRebuild' && projectName !== 'UA') {
    Logger.log(`Invalid project name. Use 'Clustox', 'SimRebuild', or 'UA'`);
    return;
  }
  fetchJiraProjectData(projectName);
}

function resetAllJiraData() {
  var sheets = ['Clustox_Issues', 'Clustox_Worklogs', 'Clustox_Transitions',
    'SimRebuild_Issues', 'SimRebuild_Worklogs', 'SimRebuild_Transitions',
    'UA_Issues', 'UA_Worklogs', 'UA_Transitions',
    'Master_Issues', 'Master_Worklogs', 'Master_Transitions', 'Transposed_Transitions'];
  for (var i = 0; i < sheets.length; i++) {
    clearSheet(sheets[i]);
  }
  Logger.log("✅ All Jira data sheets cleared.");
}

function weeklyJiraFetch() {
  Logger.log("=".repeat(60));
  Logger.log("🕐 Weekly Jira Fetch Started");
  Logger.log(`📅 Time: ${new Date()}`);
  Logger.log("=".repeat(60));
  
  fetchAndMergeAllProjects();
  
  Logger.log("=".repeat(60));
  Logger.log("✅ Weekly Jira Fetch, Duplicate Cleanup, Merge, and Transpose Completed");
  Logger.log("=".repeat(60));
}
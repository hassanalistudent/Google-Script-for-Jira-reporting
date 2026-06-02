/**
 * Jira Utilities - Core reusable functions for Jira integration
 */

// ========== CONFIGURATION GETTERS ==========

function getJiraConfig(projectName) {
  var configs = {
    Clustox: {
      name: 'Clustox',
      domain: PropertiesService.getScriptProperties().getProperty('JIRA_DOMAIN'),
      email: PropertiesService.getScriptProperties().getProperty('JIRA_EMAIL'),
      token: PropertiesService.getScriptProperties().getProperty('JIRA_TOKEN'),
      hasSquadField: false,
      useSameSquadMapping: true,
      outputPrefix: 'Clustox'
    },
    SimRebuild: {
      name: 'SimRebuild',
      domain: PropertiesService.getScriptProperties().getProperty('JIRA_DOMAIN_SIM_REBUILD'),
      email: PropertiesService.getScriptProperties().getProperty('JIRA_EMAIL_SIM_REBUILD'),
      token: PropertiesService.getScriptProperties().getProperty('JIRA_TOKEN_SIM_REBUILD'),
      hasSquadField: true,
      squadFieldId: 'customfield_11020',
      useSameSquadMapping: false,
      outputPrefix: 'SimRebuild'
    },
    UA: {
      name: 'UA',
      domain: PropertiesService.getScriptProperties().getProperty('JIRA_DOMAIN_UA'),
      email: PropertiesService.getScriptProperties().getProperty('JIRA_EMAIL_UA'),
      token: PropertiesService.getScriptProperties().getProperty('JIRA_TOKEN_UA'),
      hasSquadField: false,
      useSameSquadMapping: true,
      outputPrefix: 'UA',
      projectFilter: 'URSP'
    }
  };
  
  return configs[projectName];
}

function getJiraHeaders(config) {
  return {
    "Authorization": "Basic " + Utilities.base64Encode(config.email + ":" + config.token),
    "Accept": "application/json"
  };
}

// ========== SQUAD MAPPING (Shared across Clustox and UA) ==========

var SQUAD_MAPPING = {
  'Abdullah Sohail': 'Beatles', 'Arham': 'Beatles', 'Uniza Jabbar': 'Beatles',
  'Zaman Suhail': 'Beatles', 'hussam': 'Beatles', 'Maha Anis': 'Beatles',
  'Khizra Sohail': 'Beatles', 'Iqra Habib': 'Beatles', 'Ahsan Ejaz': 'Beatles',
  'Qaisar': 'Beatles', 'Ata Rabi': 'Beatles', 'Maryam Rashid': 'Beatles',
  'Hadiqa Mazhar': 'Rolling Stones', 'Ilse Ferman': 'Rolling Stones',
  'Fauzia Durrani': 'Rolling Stones', 'Muhammad Faiq': 'Rolling Stones',
  'Syeda Kainat Nasir': 'Rolling Stones', 'Dur E Samin': 'Rolling Stones',
  'Huzaifa Aslam': 'Rolling Stones', 'Mohsin Hameed': 'Rolling Stones',
  'Abuzar Asif': 'Rolling Stones', 'Ayesha Shahid': 'Rolling Stones'
};

var DEFAULT_SQUAD = 'Beatles';

function getSquadFromAssignee(assignee) {
  if (!assignee || assignee === '') return DEFAULT_SQUAD;
  var cleanName = assignee.toString().trim();
  if (SQUAD_MAPPING[cleanName]) return SQUAD_MAPPING[cleanName];
  for (var key in SQUAD_MAPPING) {
    if (key.toLowerCase() === cleanName.toLowerCase()) return SQUAD_MAPPING[key];
  }
  return DEFAULT_SQUAD;
}

// ========== MERGE FUNCTIONS ==========

function mergeAllProjectData() {
  Logger.log("=".repeat(60));
  Logger.log("🔄 MERGING ALL PROJECT DATA INTO MASTER SHEETS");
  Logger.log("=".repeat(60));
  
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var allProjects = ['Clustox', 'SimRebuild', 'UA'];
  
  function toShortDate(dateValue) {
    if (!dateValue || dateValue === "") return "";
    if (dateValue instanceof Date) return formatDateUTC(dateValue);
    if (typeof dateValue === 'string') {
      var dateMatch = dateValue.match(/(\d{4})-(\d{2})-(\d{2})/);
      if (dateMatch) return dateMatch[1] + "-" + dateMatch[2] + "-" + dateMatch[3];
    }
    var parsed = parseDateUTC(dateValue);
    return parsed ? formatDateUTC(parsed) : dateValue;
  }
  
  function toShortDateOrNull(dateValue) {
    var shortDate = toShortDate(dateValue);
    return shortDate !== "" ? shortDate : null;
  }
  
  // Collect issues data for mapping
  var issuesMap = {};
  for (var p = 0; p < allProjects.length; p++) {
    var projectName = allProjects[p];
    var issuesSheet = spreadsheet.getSheetByName(`${projectName}_Issues`);
    if (issuesSheet && issuesSheet.getLastRow() > 1) {
      var issuesData = issuesSheet.getDataRange().getValues();
      for (var i = 1; i < issuesData.length; i++) {
        var row = issuesData[i];
        var mapKey = projectName + "_" + row[0];
        issuesMap[mapKey] = {
          project: row[1] || "",
          currentStatus: row[9] || "",
          assignee: row[4] || "",
          assigneeEmail: row[5] || ""
        };
      }
    }
  }
  
  // Master sheet configurations
  var masterSheets = [
    {
      name: 'Master_Issues',
      headers: [
        "Issue Key", "Project Source", "Project", "Issue Type", "Squad", "Assignee", "Assignee Email", "Story Points",
        "Created", "Resolved", "Current Status", "Status Category",
        "First Assigned Date", "First In Progress Date", "First Done Date"
      ]
    },
    {
      name: 'Master_Worklogs',
      headers: [
        "Issue Key", "Project Source", "Date", "Time Spent (seconds)", "Time in Hours", "Author", "Author Email", "Current Status"
      ]
    },
    {
      name: 'Master_Transitions',
      headers: [
        "Issue Key", "Project Source", "Project", "Status", "Entered At", "Exited At", "Duration (hours)",
        "Current Status", "Assignee", "Assignee Email"
      ]
    }
  ];
  
  // Create or clear master sheets
  for (var m = 0; m < masterSheets.length; m++) {
    var masterSheet = spreadsheet.getSheetByName(masterSheets[m].name);
    if (masterSheet) {
      masterSheet.clear();
      Logger.log(`🔄 Cleared existing ${masterSheets[m].name}`);
    } else {
      masterSheet = spreadsheet.insertSheet(masterSheets[m].name);
      Logger.log(`📊 Created new ${masterSheets[m].name}`);
    }
    masterSheet.appendRow(masterSheets[m].headers);
    masterSheet.setFrozenRows(1);
  }
  
  var allIssues = [];
  var allWorklogs = [];
  var allTransitions = [];
  
  for (var p = 0; p < allProjects.length; p++) {
    var projectName = allProjects[p];
    Logger.log(`\n📊 Processing ${projectName}...`);
    
    // Get Issues
    var issuesSheet = spreadsheet.getSheetByName(`${projectName}_Issues`);
    if (issuesSheet && issuesSheet.getLastRow() > 1) {
      var issuesData = issuesSheet.getDataRange().getValues();
      for (var i = 1; i < issuesData.length; i++) {
        var row = issuesData[i];
        allIssues.push([
          row[0], projectName, row[1], row[2], row[3], row[4], row[5], row[6],
          toShortDateOrNull(row[7]), toShortDateOrNull(row[8]), row[9], row[10],
          toShortDateOrNull(row[11]), toShortDateOrNull(row[12]), toShortDateOrNull(row[13])
        ]);
      }
      Logger.log(`   ✅ Collected ${issuesData.length - 1} issues`);
    }
    
    // Get Worklogs
    var worklogsSheet = spreadsheet.getSheetByName(`${projectName}_Worklogs`);
    if (worklogsSheet && worklogsSheet.getLastRow() > 1) {
      var worklogsData = worklogsSheet.getDataRange().getValues();
      for (var i = 1; i < worklogsData.length; i++) {
        var row = worklogsData[i];
        var mapKey = projectName + "_" + row[0];
        var currentStatus = issuesMap[mapKey] ? issuesMap[mapKey].currentStatus : "";
        allWorklogs.push([
          row[0], projectName, toShortDate(row[1]), row[2], row[3], row[4], row[5], currentStatus
        ]);
      }
      Logger.log(`   ✅ Collected ${worklogsData.length - 1} worklogs`);
    }
    
    // Get Transitions
    var transitionsSheet = spreadsheet.getSheetByName(`${projectName}_Transitions`);
    if (transitionsSheet && transitionsSheet.getLastRow() > 1) {
      var transitionsData = transitionsSheet.getDataRange().getValues();
      for (var i = 1; i < transitionsData.length; i++) {
        var row = transitionsData[i];
        var mapKey = projectName + "_" + row[0];
        var issueInfo = issuesMap[mapKey] || {};
        allTransitions.push([
          row[0], projectName, issueInfo.project || "", row[1],
          toShortDateOrNull(row[2]), toShortDateOrNull(row[3]), row[4],
          issueInfo.currentStatus || "", issueInfo.assignee || "", issueInfo.assigneeEmail || ""
        ]);
      }
      Logger.log(`   ✅ Collected ${transitionsData.length - 1} transitions`);
    }
  }
  
  // Write to master sheets
  var masterIssues = spreadsheet.getSheetByName('Master_Issues');
  var masterWorklogs = spreadsheet.getSheetByName('Master_Worklogs');
  var masterTransitions = spreadsheet.getSheetByName('Master_Transitions');
  
  if (allIssues.length > 0) appendBatchToSheet(masterIssues, allIssues);
  if (allWorklogs.length > 0) appendBatchToSheet(masterWorklogs, allWorklogs);
  if (allTransitions.length > 0) appendBatchToSheet(masterTransitions, allTransitions);
  
  Logger.log("\n" + "=".repeat(60));
  Logger.log("✅ MERGE COMPLETED!");
  Logger.log(`   Master_Issues: ${allIssues.length} rows`);
  Logger.log(`   Master_Worklogs: ${allWorklogs.length} rows`);
  Logger.log(`   Master_Transitions: ${allTransitions.length} rows`);
  Logger.log("=".repeat(60));
}

// ========== UTC DATE HELPER FUNCTIONS ==========

function parseDateUTC(dateString) {
  if (!dateString) return null;
  try {
    if (typeof dateString === 'string' && dateString.includes('T')) {
      var dateMatch = dateString.match(/(\d{4})-(\d{2})-(\d{2})/);
      if (dateMatch) {
        return new Date(Date.UTC(parseInt(dateMatch[1]), parseInt(dateMatch[2]) - 1, parseInt(dateMatch[3])));
      }
    }
    if (typeof dateString === 'string' && dateString.match(/^\d{4}-\d{2}-\d{2}$/)) {
      var parts = dateString.split('-');
      return new Date(Date.UTC(parseInt(parts[0]), parseInt(parts[1]) - 1, parseInt(parts[2])));
    }
    var date = new Date(dateString);
    if (!isNaN(date.getTime())) {
      return new Date(Date.UTC(date.getUTCFullYear(), date.getUTCMonth(), date.getUTCDate()));
    }
    return null;
  } catch(e) {
    return null;
  }
}

function formatDateUTC(date) {
  if (!date) return "";
  if (!(date instanceof Date)) date = new Date(date);
  if (isNaN(date.getTime())) return "";
  var year = date.getUTCFullYear();
  var month = (date.getUTCMonth() + 1).toString().padStart(2, '0');
  var day = date.getUTCDate().toString().padStart(2, '0');
  return `${year}-${month}-${day}`;
}

function getTodayUTC() {
  var today = new Date();
  return formatDateUTC(today);
}

// ========== SHEET OPERATIONS ==========

function getOrCreateSheet(spreadsheet, sheetName, headers) {
  var sheet = spreadsheet.getSheetByName(sheetName);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(sheetName);
    Logger.log(`📊 Created new sheet: ${sheetName}`);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
    sheet.setFrozenRows(1);
    Logger.log(`Sheet initialized with headers: ${sheetName}`);
  }
  return sheet;
}

function appendBatchToSheet(sheet, rows) {
  if (rows.length === 0) return;
  try {
    var startRow = sheet.getLastRow() + 1;
    var range = sheet.getRange(startRow, 1, rows.length, rows[0].length);
    range.setValues(rows);
    SpreadsheetApp.flush();
    Logger.log(`✅ Appended ${rows.length} rows to ${sheet.getName()}`);
  } catch (e) {
    Logger.log(`Error writing to sheet ${sheet.getName()}: ${e.toString()}`);
  }
}

// ========== EMAIL MAPPING FROM CONFIG SHEET ==========

var emailMappingCache = null;
var emailMappingLastLoad = null;

/**
 * Load email mapping from Emp_email_config sheet
 * @returns {Object} Map of names to emails
 */
function loadEmailMapping() {
  // Check cache (refresh every 5 minutes)
  if (emailMappingCache && emailMappingLastLoad && (Date.now() - emailMappingLastLoad) < 300000) {
    return emailMappingCache;
  }
  
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = spreadsheet.getSheetByName('Emp_email_config');
  
  if (!sheet) {
    Logger.log("⚠️ Emp_email_config sheet not found! Email mapping unavailable.");
    return {};
  }
  
  var data = sheet.getDataRange().getValues();
  var mapping = {};
  
  // Assume headers: Code, Name, Email
  for (var i = 1; i < data.length; i++) {
    var name = data[i][1]; // Name column
    var email = data[i][2]; // Email column
    
    if (name && email) {
      mapping[name] = email;
      // Also add lowercase version for case-insensitive matching
      mapping[name.toLowerCase()] = email;
    }
  }
  
  Logger.log(`📧 Loaded ${Object.keys(mapping).length / 2} email mappings from Emp_email_config`);
  
  emailMappingCache = mapping;
  emailMappingLastLoad = Date.now();
  
  return mapping;
}

/**
 * Get email by name from mapping
 * @param {string} name - Person's name
 * @returns {string} Email address or empty string
 */
function getEmailFromMapping(name) {
  if (!name) return "";
  
  var mapping = loadEmailMapping();
  
  // Try direct match
  if (mapping[name]) return mapping[name];
  
  // Try case-insensitive match
  var lowerName = name.toLowerCase();
  if (mapping[lowerName]) return mapping[lowerName];
  
  // Try partial match (for names that might have extra spaces)
  for (var key in mapping) {
    if (key.toLowerCase() === lowerName) {
      return mapping[key];
    }
  }
  
  return "";
}

function clearSheet(sheetName) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  if (sheet) {
    sheet.clear();
    Logger.log(`✅ ${sheetName} sheet cleared.`);
  }
}
/**
 * Menu Builder - Creates custom menu in Google Sheets
 */

function onOpen() {
  var ui = SpreadsheetApp.getUi();
  var menu = ui.createMenu('Jira Integration');
  
  // Main fetch options
  menu.addItem('🔄 Fetch & Merge All Projects', 'fetchAndMergeAllProjects')
      .addSeparator()
      
  // Fetch Single Project submenu
  .addSubMenu(ui.createMenu('📥 Fetch Single Project')
      .addItem('Fetch Clustox', 'fetchClustoxOnly')
      .addItem('Fetch SimRebuild', 'fetchSimRebuildOnly')
      .addItem('Fetch UA', 'fetchUAOnly'))
      
  .addSeparator()
  
  // Fetch and Merge Single Project submenu
  .addSubMenu(ui.createMenu('🔄 Fetch & Merge Single Project')
      .addItem('Fetch & Merge Clustox', 'fetchClustoxAndMerge')
      .addItem('Fetch & Merge SimRebuild', 'fetchSimRebuildAndMerge')
      .addItem('Fetch & Merge UA', 'fetchUAAndMerge'))
      
  .addSeparator()
  
  // Merge options
  .addItem('🔗 Merge All Existing Data', 'mergeAllProjectData')
  .addItem('🗑️ Clear Master Sheets Only', 'clearMasterSheets')
  
  .addSeparator()
  
  // Reset Data submenu
  .addSubMenu(ui.createMenu('🗑️ Reset Data')
      .addItem('Reset Clustox Data', 'resetClustoxOnly')
      .addItem('Reset SimRebuild Data', 'resetSimRebuildOnly')
      .addItem('Reset UA Data', 'resetUAOnly')
      .addItem('Reset All Project Data', 'resetAllJiraData'))
      
  .addSeparator()
  
  // Show Statistics submenu
  .addSubMenu(ui.createMenu('📊 Show Statistics')
      .addItem('Show Clustox Stats', 'showClustoxStats')
      .addItem('Show SimRebuild Stats', 'showSimRebuildStats')
      .addItem('Show UA Stats', 'showUAStats')
      .addItem('Show Master Sheets Stats', 'showMasterStatsWrapper'))
      
  .addSeparator()
  
  // Help
  .addItem('ℹ️ About', 'showAboutInfo')
  
  .addToUi();
}

// ========== FETCH FUNCTIONS ==========

function fetchClustoxOnly() {
  fetchSingleProject('Clustox');
}

function fetchSimRebuildOnly() {
  fetchSingleProject('SimRebuild');
}

function fetchUAOnly() {
  fetchSingleProject('UA');
}

function fetchClustoxAndMerge() {
  fetchSingleProjectAndMerge('Clustox');
}

function fetchSimRebuildAndMerge() {
  fetchSingleProjectAndMerge('SimRebuild');
}

function fetchUAAndMerge() {
  fetchSingleProjectAndMerge('UA');
}

// ========== RESET FUNCTIONS ==========

function resetClustoxOnly() {
  clearSheet('Clustox_Issues');
  clearSheet('Clustox_Worklogs');
  clearSheet('Clustox_Transitions');
  Logger.log("✅ Clustox data sheets cleared.");
  SpreadsheetApp.getUi().alert('Clustox data sheets have been cleared successfully!');
}

function resetSimRebuildOnly() {
  clearSheet('SimRebuild_Issues');
  clearSheet('SimRebuild_Worklogs');
  clearSheet('SimRebuild_Transitions');
  Logger.log("✅ SimRebuild data sheets cleared.");
  SpreadsheetApp.getUi().alert('SimRebuild data sheets have been cleared successfully!');
}

function resetUAOnly() {
  clearSheet('UA_Issues');
  clearSheet('UA_Worklogs');
  clearSheet('UA_Transitions');
  Logger.log("✅ UA data sheets cleared.");
  SpreadsheetApp.getUi().alert('UA data sheets have been cleared successfully!');
}

// ========== STATISTICS FUNCTIONS ==========

function showClustoxStats() {
  showDetailedStats('Clustox');
}

function showSimRebuildStats() {
  showDetailedStats('SimRebuild');
}

function showUAStats() {
  showDetailedStats('UA');
}

// Wrapper function to avoid recursion
function showMasterStatsWrapper() {
  showMasterStats();
}

// ========== DETAILED STATS FUNCTION ==========

function showDetailedStats(projectName) {
  Logger.log("\n" + "=".repeat(60));
  Logger.log(`📊 ${projectName.toUpperCase()} STATISTICS`);
  Logger.log("=".repeat(60));
  
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  
  // Issues Statistics
  var issuesSheet = spreadsheet.getSheetByName(`${projectName}_Issues`);
  if (issuesSheet && issuesSheet.getLastRow() > 1) {
    var issuesData = issuesSheet.getDataRange().getValues();
    var issuesCount = issuesData.length - 1;
    var uniqueAssignees = new Set();
    var uniqueSquads = new Set();
    var statusCount = {};
    
    for (var i = 1; i < issuesData.length; i++) {
      var assignee = issuesData[i][4];
      var squad = issuesData[i][3];
      var status = issuesData[i][8];
      
      if (assignee) uniqueAssignees.add(assignee);
      if (squad) uniqueSquads.add(squad);
      if (status) statusCount[status] = (statusCount[status] || 0) + 1;
    }
    
    Logger.log(`\n📋 ISSUES (${projectName}_Issues):`);
    Logger.log(`   - Total issues: ${issuesCount}`);
    Logger.log(`   - Unique assignees: ${uniqueAssignees.size}`);
    Logger.log(`   - Unique squads: ${uniqueSquads.size}`);
    
    // Show top 5 statuses
    var statusList = [];
    for (var key in statusCount) {
      statusList.push({ key: key, count: statusCount[key] });
    }
    statusList.sort(function(a, b) { return b.count - a.count; });
    
    Logger.log(`   - Top statuses:`);
    for (var i = 0; i < Math.min(statusList.length, 5); i++) {
      Logger.log(`     ${statusList[i].key}: ${statusList[i].count} issues`);
    }
  } else {
    Logger.log(`\n📋 ISSUES (${projectName}_Issues): No data found`);
  }
  
  // Worklogs Statistics
  var worklogsSheet = spreadsheet.getSheetByName(`${projectName}_Worklogs`);
  if (worklogsSheet && worklogsSheet.getLastRow() > 1) {
    var worklogsData = worklogsSheet.getDataRange().getValues();
    var worklogsCount = worklogsData.length - 1;
    var totalSeconds = 0;
    var uniqueAuthors = new Set();
    
    for (var i = 1; i < worklogsData.length; i++) {
      var seconds = worklogsData[i][2];
      var author = worklogsData[i][4];
      
      if (seconds && typeof seconds === 'number') totalSeconds += seconds;
      if (author) uniqueAuthors.add(author);
    }
    
    var totalHours = (totalSeconds / 3600).toFixed(2);
    
    Logger.log(`\n📝 WORKLOGS (${projectName}_Worklogs):`);
    Logger.log(`   - Total entries: ${worklogsCount}`);
    Logger.log(`   - Total time spent: ${totalHours} hours`);
    Logger.log(`   - Unique authors: ${uniqueAuthors.size}`);
  } else {
    Logger.log(`\n📝 WORKLOGS (${projectName}_Worklogs): No data found`);
  }
  
  // Transitions Statistics
  var transitionsSheet = spreadsheet.getSheetByName(`${projectName}_Transitions`);
  if (transitionsSheet && transitionsSheet.getLastRow() > 1) {
    var transitionsData = transitionsSheet.getDataRange().getValues();
    var transitionsCount = transitionsData.length - 1;
    
    Logger.log(`\n🔄 TRANSITIONS (${projectName}_Transitions):`);
    Logger.log(`   - Total transitions: ${transitionsCount}`);
  } else {
    Logger.log(`\n🔄 TRANSITIONS (${projectName}_Transitions): No data found`);
  }
  
  Logger.log("\n" + "=".repeat(60));
  
  // Show alert dialog
  var ui = SpreadsheetApp.getUi();
  ui.alert(`${projectName} Statistics`, 
    `Total Issues: ${issuesSheet ? issuesSheet.getLastRow() - 1 : 0}\n` +
    `Total Worklogs: ${worklogsSheet ? worklogsSheet.getLastRow() - 1 : 0}\n` +
    `Total Transitions: ${transitionsSheet ? transitionsSheet.getLastRow() - 1 : 0}\n\n` +
    `Check the execution log for detailed statistics.`, 
    ui.ButtonSet.OK);
}

// ========== ABOUT FUNCTION ==========

function showAboutInfo() {
  var ui = SpreadsheetApp.getUi();
  ui.alert('Jira Integration Tool', 
    'Version: 2.0\n\n' +
    'Features:\n' +
    '• Fetch data from Clustox, SimRebuild, and UA Jira projects\n' +
    '• Automatic date range detection (fetches only missing data)\n' +
    '• Normalized data structure (Issues, Worklogs, Transitions)\n' +
    '• Master sheets for cross-project analysis\n' +
    '• Status transition tracking\n' +
    '• Squad mapping support\n\n' +
    'Sheets Created:\n' +
    '• [Project]_Issues - Issue-level information\n' +
    '• [Project]_Worklogs - Time tracking entries\n' +
    '• [Project]_Transitions - Status change history\n' +
    '• Master_Issues - Combined issues from all projects\n' +
    '• Master_Worklogs - Combined worklogs from all projects\n' +
    '• Master_Transitions - Combined transitions from all projects\n\n' +
    'Weekly trigger: Runs every Monday at 9 AM\n\n' +
    'For support, contact your administrator.', 
    ui.ButtonSet.OK);
}

// ========== HELPER FUNCTION FOR OLD COMPATIBILITY ==========

// Keep old function names for backward compatibility
function resetJiraData(sheetName) {
  if (sheetName.includes('Clustox')) {
    resetClustoxOnly();
  } else if (sheetName.includes('SimRebuild')) {
    resetSimRebuildOnly();
  } else if (sheetName.includes('UA')) {
    resetUAOnly();
  }
}

function showJiraDataStats(sheetName) {
  if (sheetName.includes('Clustox')) {
    showClustoxStats();
  } else if (sheetName.includes('SimRebuild')) {
    showSimRebuildStats();
  } else if (sheetName.includes('UA')) {
    showUAStats();
  }
}
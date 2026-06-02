/**
 * Simple transpose of Entered At and Exited At dates from Master_Transitions sheet
 * with conditional fields for each status (0 or 1)
 * ONLY tracks: Done, Ready to Deploy, IN QA, IN REVIEW, In Progress, Backlog
 * Adds: Project, Assignee, and Squad from Master_Issues
 */
function simpleTranspose() {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var sourceSheet = spreadsheet.getSheetByName('Master_Transitions');
  var issuesSheet = spreadsheet.getSheetByName('Master_Issues');
  
  if (!sourceSheet) {
    Logger.log("❌ Master_Transitions sheet not found!");
    return;
  }
  
  if (!issuesSheet) {
    Logger.log("❌ Master_Issues sheet not found!");
    return;
  }
  
  // Create a lookup map from Master_Issues
  // Key: "ProjectSource_IssueKey" -> {project, assignee, squad}
  var issuesMap = {};
  var issuesData = issuesSheet.getDataRange().getValues();
  
  // Skip header row
  for (var i = 1; i < issuesData.length; i++) {
    var row = issuesData[i];
    var issueKey = row[0];           // Issue Key
    var projectSource = row[1];       // Project Source
    var project = row[2];             // Project name
    var assignee = row[5] || "";      // Assignee (column index 5 based on Master_Issues headers)
    var squad = row[4] || "";         // Squad (column index 4 based on Master_Issues headers)
    
    var mapKey = projectSource + "_" + issueKey;
    issuesMap[mapKey] = {
      project: project,
      assignee: assignee,
      squad: squad
    };
  }
  
  Logger.log(`📋 Loaded ${Object.keys(issuesMap).length} issues from Master_Issues`);
  
  var data = sourceSheet.getDataRange().getValues();
  
  // Helper function to normalize status text (case-insensitive, remove spaces, handle variations)
  function normalizeStatus(status) {
    if (!status) return '';
    
    // Convert to lowercase and trim
    var normalized = status.toString().toLowerCase().trim();
    
    // Replace spaces and special characters with underscore
    normalized = normalized.replace(/[\s\/\-]+/g, '_');
    
    // Map variations to standard names
    var statusMap = {
      // Done variations
      'done': 'done',
      'closed': 'done',
      'resolved': 'done',
      'completed': 'done',
      'finished': 'done',
      
      // Ready to Deploy variations
      'ready_to_deploy': 'ready_to_deploy',
      'readytodeploy': 'ready_to_deploy',
      'ready_for_deploy': 'ready_to_deploy',
      'ready_for_deployment': 'ready_to_deploy',
      
      // IN QA variations
      'in_qa': 'in_qa',
      'inqa': 'in_qa',
      'qa': 'in_qa',
      'ready_for_qa': 'in_qa',
      
      // IN REVIEW variations
      'in_review': 'in_review',
      'inreview': 'in_review',
      'review': 'in_review',
      'code_review': 'in_review',
      
      // In Progress variations
      'in_progress': 'in_progress',
      'inprogress': 'in_progress',
      'progress': 'in_progress',
      'dev': 'in_progress',
      
      // Backlog variations (including To Do)
      'backlog': 'backlog',
      'to_do': 'backlog',
      'todo': 'backlog',
      'to do': 'backlog',
      'open': 'backlog'
    };
    
    // Check exact match in map
    if (statusMap[normalized]) {
      return statusMap[normalized];
    }
    
    return normalized;
  }
  
  // Helper function to format date from any format to mm/dd/yyyy
  function formatDate(dateValue) {
    if (!dateValue) return '';
    
    var dateString = dateValue.toString();
    var match = dateString.match(/(\d{4})-(\d{2})-(\d{2})/);
    if (match) {
      return match[2] + '/' + match[3] + '/' + match[1];
    }
    
    if (dateValue instanceof Date && !isNaN(dateValue)) {
      var month = (dateValue.getMonth() + 1).toString().padStart(2, '0');
      var day = dateValue.getDate().toString().padStart(2, '0');
      var year = dateValue.getFullYear();
      return month + '/' + day + '/' + year;
    }
    
    return dateString;
  }
  
  // Define the specific statuses to track (in desired order)
  var targetStatuses = [
    'Backlog',
    'In Progress',
    'IN REVIEW',
    'IN QA',
    'Ready to Deploy',
    'Done'
  ];
  
  // Create a mapping from normalized to display names
  var targetMap = {};
  for (var i = 0; i < targetStatuses.length; i++) {
    var normalized = normalizeStatus(targetStatuses[i]);
    targetMap[normalized] = targetStatuses[i];
  }
  
  // Convert to array of unique status objects
  var uniqueStatuses = [];
  for (var key in targetMap) {
    uniqueStatuses.push({
      normalized: key,
      display: targetMap[key]
    });
  }
  
  // Sort in the order of targetStatuses
  uniqueStatuses.sort(function(a, b) {
    var indexA = targetStatuses.indexOf(a.display);
    var indexB = targetStatuses.indexOf(b.display);
    return indexA - indexB;
  });
  
  Logger.log(`📋 Tracking ${uniqueStatuses.length} statuses: ${uniqueStatuses.map(s => s.display).join(', ')}`);
  
  // Build headers - Added Project, Assignee, Squad columns
  var headers = [
    'Issue Key', 'Project Source', 'Project', 'Assignee', 'Squad', 
    'Status', 'Event Type', 'Event Date'
  ];
  for (var s = 0; s < uniqueStatuses.length; s++) {
    var statusName = uniqueStatuses[s].normalized;
    headers.push('enter_' + statusName);
    headers.push('exit_' + statusName);
  }
  
  // Output array
  var output = [headers];
  var processedCount = 0;
  var skippedCount = 0;
  var noMatchCount = 0;
  
  // Process each row (skip header row)
  // Based on your data structure, columns are:
  // [0] = Issue Key
  // [1] = Project Source  
  // [2] = Project (from transitions - might be different from issues)
  // [3] = Status (actual status value like "To Do", "In Progress", "Done")
  // [4] = Entered At
  // [5] = Exited At
  // [6] = Duration (hours)
  
  for (var i = 1; i < data.length; i++) {
    var issueKey = data[i][0];
    var projectSource = data[i][1];
    var currentStatus = data[i][3]; // Status value
    var enteredAt = data[i][4];
    var exitedAt = data[i][5];
    
    // Skip if status is empty
    if (!currentStatus) {
      skippedCount++;
      continue;
    }
    
    // Look up issue details from Master_Issues
    var mapKey = projectSource + "_" + issueKey;
    var issueDetails = issuesMap[mapKey];
    
    var project = "";
    var assignee = "";
    var squad = "";
    
    if (issueDetails) {
      project = issueDetails.project;
      assignee = issueDetails.assignee;
      squad = issueDetails.squad;
    } else {
      noMatchCount++;
      if (noMatchCount <= 10) {
        Logger.log(`⚠️ No match in Master_Issues for: ${mapKey}`);
      }
    }
    
    // Normalize the current status for comparison
    var currentStatusNormalized = normalizeStatus(currentStatus);
    
    // Find if this normalized status matches any target
    var matchedStatus = null;
    for (var s = 0; s < uniqueStatuses.length; s++) {
      if (uniqueStatuses[s].normalized === currentStatusNormalized) {
        matchedStatus = uniqueStatuses[s];
        break;
      }
    }
    
    // Skip if status is not one of our target statuses
    if (!matchedStatus) {
      skippedCount++;
      continue;
    }
    
    processedCount++;
    
    // Process Entered At event (when status was entered)
    if (enteredAt && enteredAt !== '') {
      var enteredRow = [
        issueKey, projectSource, project, assignee, squad,
        matchedStatus.display, 'Entered At', formatDate(enteredAt)
      ];
      
      // Add 0/1 flags for each status
      for (var s = 0; s < uniqueStatuses.length; s++) {
        if (uniqueStatuses[s].normalized === currentStatusNormalized) {
          enteredRow.push(1); // enter_xxx = 1
          enteredRow.push(0); // exit_xxx = 0
        } else {
          enteredRow.push(0); // enter_xxx = 0
          enteredRow.push(0); // exit_xxx = 0
        }
      }
      output.push(enteredRow);
    }
    
    // Process Exited At event (when status was exited)
    if (exitedAt && exitedAt !== '') {
      var exitedRow = [
        issueKey, projectSource, project, assignee, squad,
        matchedStatus.display, 'Exited At', formatDate(exitedAt)
      ];
      
      // Add 0/1 flags for each status
      for (var s = 0; s < uniqueStatuses.length; s++) {
        if (uniqueStatuses[s].normalized === currentStatusNormalized) {
          exitedRow.push(0); // enter_xxx = 0
          exitedRow.push(1); // exit_xxx = 1
        } else {
          exitedRow.push(0); // enter_xxx = 0
          exitedRow.push(0); // exit_xxx = 0
        }
      }
      output.push(exitedRow);
    }
  }
  
  Logger.log(`\n📊 Processed: ${processedCount} matching rows, ${skippedCount} skipped rows`);
  if (noMatchCount > 0) {
    Logger.log(`⚠️ ${noMatchCount} rows had no matching issue in Master_Issues`);
  }
  
  // Clear or create destination sheet
  var newSheet = spreadsheet.getSheetByName('Transposed_Transitions');
  if (newSheet) {
    newSheet.clear();
    Logger.log("🔄 Cleared existing Transposed_Transitions sheet");
  } else {
    newSheet = spreadsheet.insertSheet('Transposed_Transitions');
    Logger.log("📊 Created new Transposed_Transitions sheet");
  }
  
  // Write data
  if (output.length > 1) {
    newSheet.getRange(1, 1, output.length, output[0].length).setValues(output);
    
    // Format the sheet
    newSheet.getRange(1, 1, 1, output[0].length).setFontWeight('bold');
    newSheet.autoResizeColumns(1, output[0].length);
    
    // Format date column (column H - index 8) as date
    var dateRange = newSheet.getRange(2, 8, output.length - 1, 1);
    dateRange.setNumberFormat("mm/dd/yyyy");
    
    Logger.log("=".repeat(60));
    Logger.log(`✅ Done! Created 'Transposed_Transitions' with ${output.length - 1} rows`);
    Logger.log(`📊 Statuses tracked: ${uniqueStatuses.map(s => s.display).join(' → ')}`);
    Logger.log(`📋 Columns: Issue Key, Project Source, Project, Assignee, Squad, Status, Event Type, Event Date, plus enter/exit flags for each status`);
  } else {
    Logger.log("⚠️ No data to write. Check that status names in Master_Transitions match the target list.");
    Logger.log("Target statuses: " + targetStatuses.join(', '));
  }
  Logger.log("=".repeat(60));
}
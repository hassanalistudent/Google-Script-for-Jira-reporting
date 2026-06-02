/**
 * PostgreSQL - Fixed data fetching with proper function calls
 * Reads configuration from Script Properties
 * Reads email-to-name mapping from Google Sheet
 * Transforms attendance data into unpivoted/long format for Power BI
 */

// ========== DATABASE CONFIGURATION ==========

function getPGConfig() {
  var scriptProperties = PropertiesService.getScriptProperties();
  
  return {
    host: scriptProperties.getProperty('host'),
    port: parseInt(scriptProperties.getProperty('port')) || 5432,
    database: scriptProperties.getProperty('database'),
    user: scriptProperties.getProperty('user'),
    password: scriptProperties.getProperty('password')
  };
}

function getPostgresConnection() {
  var config = getPGConfig();
  
  // Validate configuration
  if (!config.host || !config.database || !config.user || !config.password) {
    Logger.log('❌ Missing database configuration in Script Properties');
    Logger.log('   Required properties: host, port, database, user, password');
    return null;
  }
  
  var url = 'jdbc:postgresql://' + config.host + ':' + config.port + '/' + config.database;
  
  try {
    Logger.log('🔌 Connecting to: ' + config.host + ':' + config.port + '/' + config.database);
    return Jdbc.getConnection(url, config.user, config.password);
  } catch (e) {
    Logger.log('❌ Connection failed: ' + e.toString());
    return null;
  }
}

// ========== READ EMAIL CONFIG FROM GOOGLE SHEET (REVERSE MAPPING) ==========

function getEmailNameMapping() {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var sheetName = "Emp_email_config";
  var sheet = spreadsheet.getSheetByName(sheetName);
  
  if (!sheet) {
    Logger.log(`⚠️ Sheet "${sheetName}" not found!`);
    Logger.log(`   Please create a sheet named "${sheetName}" with columns: Code, Name, Email`);
    return { nameMap: {}, codeMap: {} };
  }
  
  var data = sheet.getDataRange().getValues();
  if (data.length < 2) {
    Logger.log(`⚠️ No data found in "${sheetName}" sheet`);
    return { nameMap: {}, codeMap: {} };
  }
  
  var emailToNameMap = {};
  var emailToCodeMap = {};
  
  // IMPORTANT: Your sheet structure is: Column A=Code, Column B=Name, Column C=Email
  for (var i = 1; i < data.length; i++) {
    var code = data[i][0];     // Column A: Code
    var name = data[i][1];     // Column B: Name
    var email = data[i][2];    // Column C: Email
    
    if (email) {
      // Map EMAIL -> NAME (reverse of what your Jira function does)
      emailToNameMap[email] = name || email;
      emailToNameMap[email.toLowerCase()] = name || email; // Case-insensitive
      
      if (code) {
        emailToCodeMap[email] = code;
        emailToCodeMap[email.toLowerCase()] = code;
      }
    }
  }
  
  Logger.log(`   📋 Loaded ${Object.keys(emailToNameMap).length / 2} email-to-name mappings from sheet`);
  return { nameMap: emailToNameMap, codeMap: emailToCodeMap };
}

// Helper function to get name from email with fallback
function getNameFromEmail(email, mapping) {
  if (!email) return "";
  
  var cleanEmail = String(email).trim();
  
  // Try exact match
  if (mapping.nameMap[cleanEmail]) {
    return mapping.nameMap[cleanEmail];
  }
  
  // Try case-insensitive match
  var lowerEmail = cleanEmail.toLowerCase();
  if (mapping.nameMap[lowerEmail]) {
    return mapping.nameMap[lowerEmail];
  }
  
  // Return email if no mapping found
  return email;
}

// ========== FETCH AND TRANSFORM ATTENDANCE DATA (UNPIVOTED/LONG FORMAT) ==========

function fetchAndTransformAttendanceData() {
  Logger.log("📊 Fetching and transforming attendance data into long format...");
  
  // First, load the email-to-name mapping from Google Sheet
  var mapping = getEmailNameMapping();
  
  var sql = `
    SELECT 
      emp.code,
      emp.email,
      TO_CHAR(ats.from_date, 'YYYY-MM') AS year_month,
      ats.from_date,
      ats.to_date,
      ats.presents,
      ats.absents,
      ats.leaves,
      ats.late_arrivals,
      ats.early_lefts,
      ats.overtimes,
      ats.worked_hours,
      ats.expected_hours,
      ats.status,
      ats.created_at
    FROM attendance_summaries AS ats
    INNER JOIN employees emp 
      ON ats.employee_id = emp.id
    WHERE EXTRACT(YEAR FROM ats.to_date) = 2026
    ORDER BY emp.email, ats.from_date
  `;
  
  var conn = null;
  var stmt = null;
  var results = null;
  var unpivotedData = [];
  var mappedCount = 0;
  var totalCount = 0;
  
  try {
    conn = getPostgresConnection();
    if (!conn) return unpivotedData;
    
    stmt = conn.createStatement();
    results = stmt.executeQuery(sql);
    
    // Define the metrics to unpivot
    var metrics = [
      { field: 'presents', name: 'Presents', type: 'numeric' },
      { field: 'absents', name: 'Absents', type: 'numeric' },
      { field: 'leaves', name: 'Leaves', type: 'numeric' },
      { field: 'late_arrivals', name: 'Late Arrivals', type: 'numeric' },
      { field: 'early_lefts', name: 'Early Lefts', type: 'numeric' },
      { field: 'overtimes', name: 'Overtimes', type: 'numeric' },
      { field: 'worked_hours', name: 'Worked Hours', type: 'numeric' },
      { field: 'expected_hours', name: 'Expected Hours', type: 'numeric' },
      { field: 'status', name: 'Status', type: 'text' }
    ];
    
    while (results.next()) {
      var email = results.getString('email') || "";
      var dbCode = results.getString('code') || "";
      
      // Get name and code from mapping (using REVERSE mapping: email -> name)
      var fullName = getNameFromEmail(email, mapping);
      var mappedCode = mapping.codeMap[email] || mapping.codeMap[email.toLowerCase()] || dbCode;
      
      if (fullName !== email) {
        mappedCount++;
      }
      totalCount++;
      
      var yearMonth = results.getString('year_month') || "";
      var fromDate = results.getString('from_date') || "";
      var toDate = results.getString('to_date') || "";
      var createdAt = results.getString('created_at') || "";
      
      // Create a row for each metric (unpivot)
      for (var i = 0; i < metrics.length; i++) {
        var metric = metrics[i];
        var value = results.getString(metric.field) || "";
        
        // Convert numeric values to numbers for better Power BI handling
        if (metric.type === 'numeric' && value !== "") {
          value = parseFloat(value);
          if (isNaN(value)) value = 0;
        }
        
        unpivotedData.push({
          'Code': mappedCode,
          'Employee Name': fullName,
          'Email': email,
          'Year-Month': yearMonth,
          'From Date': fromDate,
          'To Date': toDate,
          'Metric Type': metric.name,
          'Metric Value': value,
          'Created At': createdAt
        });
      }
    }
    
    Logger.log(`   ✅ Processed ${totalCount} attendance records`);
    Logger.log(`   ✅ Successfully mapped ${mappedCount} emails to names`);
    if (totalCount - mappedCount > 0) {
      Logger.log(`   ⚠️ ${totalCount - mappedCount} emails used as fallback (no mapping found)`);
    }
    Logger.log(`   ✅ Transformed ${unpivotedData.length} records into long format`);
    Logger.log(`   📊 ${unpivotedData.length / metrics.length} original records × ${metrics.length} metrics`);
    
  } catch (e) {
    Logger.log("   ❌ Query failed: " + e.toString());
  } finally {
    if (results) results.close();
    if (stmt) stmt.close();
    if (conn) conn.close();
  }
  
  return unpivotedData;
}

// ========== FETCH ALLOCATIONS DATA (Keep as is for Power BI) ==========

function fetchAllocationsData() {
  Logger.log("📊 Fetching allocations data...");
  
  var mapping = getEmailNameMapping();
  
  var sql = `
    SELECT 
      emp.code,
      emp.email,
      pr.name AS project_name,
      pa.allocation_percentage,
      pa.from_date,
      pa.to_date,
      pa.billable,
      pa.allocation_type,
      pa.billing_type,
      pa.resource_role,
      pa.status,
      pa.created_at
    FROM project_allocations AS pa
    INNER JOIN employees emp ON pa.employee_id = emp.id
    INNER JOIN projects pr ON pa.project_id = pr.id
    WHERE pa.to_date IS NULL
    ORDER BY emp.email, pr.name
  `;
  
  var conn = null;
  var stmt = null;
  var results = null;
  var data = [];
  
  try {
    conn = getPostgresConnection();
    if (!conn) return data;
    
    stmt = conn.createStatement();
    results = stmt.executeQuery(sql);
    
    while (results.next()) {
      var email = results.getString('email') || "";
      var dbCode = results.getString('code') || "";
      
      var fullName = getNameFromEmail(email, mapping);
      var mappedCode = mapping.codeMap[email] || mapping.codeMap[email.toLowerCase()] || dbCode;
      
      data.push({
        'Code': mappedCode,
        'Employee Name': fullName,
        'Email': email,
        'Project Name': results.getString('project_name') || "",
        'Allocation Percentage': parseFloat(results.getString('allocation_percentage')) || 0,
        'From Date': results.getString('from_date') || "",
        'To Date': results.getString('to_date') || "",
        'Billable': results.getString('billable') || "",
        'Allocation Type': results.getString('allocation_type') || "",
        'Billing Type': results.getString('billing_type') || "",
        'Resource Role': results.getString('resource_role') || "",
        'Status': results.getString('status') || "",
        'Created At': results.getString('created_at') || ""
      });
    }
    
    Logger.log(`   ✅ Fetched ${data.length} allocation records`);
    
  } catch (e) {
    Logger.log("   ❌ Query failed: " + e.toString());
  } finally {
    if (results) results.close();
    if (stmt) stmt.close();
    if (conn) conn.close();
  }
  
  return data;
}

// ========== DUMP UNPIVOTED ATTENDANCE TO SHEET ==========

function dumpUnpivotedAttendanceToSheet(data) {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var sheetName = "Attendance_Long_Format";
  var sheet = spreadsheet.getSheetByName(sheetName);
  
  if (sheet) {
    sheet.clear();
    Logger.log(`   🔄 Cleared existing sheet: ${sheetName}`);
  } else {
    sheet = spreadsheet.insertSheet(sheetName);
    Logger.log(`   📊 Created new sheet: ${sheetName}`);
  }
  
  // Check if data exists
  if (!data || data.length === 0) {
    sheet.appendRow(["No data found"]);
    Logger.log(`   ⚠️ No attendance data to write`);
    return;
  }
  
  // Get headers from first object
  var headers = Object.keys(data[0]);
  sheet.appendRow(headers);
  sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  sheet.setFrozenRows(1);
  
  // Write all data
  var rowsToWrite = [];
  for (var i = 0; i < data.length; i++) {
    var rowData = [];
    for (var j = 0; j < headers.length; j++) {
      rowData.push(data[i][headers[j]] !== undefined ? data[i][headers[j]] : "");
    }
    rowsToWrite.push(rowData);
  }
  
  if (rowsToWrite.length > 0) {
    sheet.getRange(2, 1, rowsToWrite.length, headers.length).setValues(rowsToWrite);
    sheet.autoResizeColumns(1, headers.length);
  }
  
  Logger.log(`   ✅ Wrote ${data.length} rows to ${sheetName}`);
}

// ========== DUMP ALLOCATIONS TO SHEET ==========

function dumpAllocationsToSheet(data) {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var sheetName = "Allocations";
  var sheet = spreadsheet.getSheetByName(sheetName);
  
  if (sheet) {
    sheet.clear();
    Logger.log(`   🔄 Cleared existing sheet: ${sheetName}`);
  } else {
    sheet = spreadsheet.insertSheet(sheetName);
    Logger.log(`   📊 Created new sheet: ${sheetName}`);
  }
  
  if (!data || data.length === 0) {
    sheet.appendRow(["No data found"]);
    Logger.log(`   ⚠️ No allocation data to write`);
    return;
  }
  
  var headers = Object.keys(data[0]);
  sheet.appendRow(headers);
  sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  sheet.setFrozenRows(1);
  
  var rowsToWrite = [];
  for (var i = 0; i < data.length; i++) {
    var rowData = [];
    for (var j = 0; j < headers.length; j++) {
      rowData.push(data[i][headers[j]] !== undefined ? data[i][headers[j]] : "");
    }
    rowsToWrite.push(rowData);
  }
  
  if (rowsToWrite.length > 0) {
    sheet.getRange(2, 1, rowsToWrite.length, headers.length).setValues(rowsToWrite);
    sheet.autoResizeColumns(1, headers.length);
  }
  
  Logger.log(`   ✅ Wrote ${data.length} rows to ${sheetName}`);
}

// ========== CREATE PIVOT READY DATA FOR POWER BI ==========

function createPowerBIAttendanceSummary() {
  Logger.log("📊 Creating Power BI ready attendance summary...");
  
  var mapping = getEmailNameMapping();
  
  var sql = `
    SELECT 
      emp.code,
      emp.email,
      TO_CHAR(ats.from_date, 'YYYY-MM') AS year_month,
      EXTRACT(YEAR FROM ats.from_date) as year,
      TO_CHAR(ats.from_date, 'Month') as month_name,
      SUM(ats.presents) as total_presents,
      SUM(ats.absents) as total_absents,
      SUM(ats.leaves) as total_leaves,
      SUM(ats.late_arrivals) as total_late_arrivals,
      SUM(ats.early_lefts) as total_early_lefts,
      SUM(ats.overtimes) as total_overtimes,
      SUM(ats.worked_hours) as total_worked_hours,
      SUM(ats.expected_hours) as total_expected_hours
    FROM attendance_summaries AS ats
    INNER JOIN employees emp 
      ON ats.employee_id = emp.id
    WHERE EXTRACT(YEAR FROM ats.to_date) = 2026
    GROUP BY emp.code, emp.email, year_month, year, month_name
    ORDER BY emp.email, year_month
  `;
  
  var conn = null;
  var stmt = null;
  var results = null;
  var summaryData = [];
  
  try {
    conn = getPostgresConnection();
    if (!conn) return summaryData;
    
    stmt = conn.createStatement();
    results = stmt.executeQuery(sql);
    
    while (results.next()) {
      var email = results.getString('email') || "";
      var dbCode = results.getString('code') || "";
      
      var fullName = getNameFromEmail(email, mapping);
      var mappedCode = mapping.codeMap[email] || mapping.codeMap[email.toLowerCase()] || dbCode;
      
      var totalWorkedHours = parseFloat(results.getString('total_worked_hours')) || 0;
      var totalExpectedHours = parseFloat(results.getString('total_expected_hours')) || 0;
      var attendanceRate = totalExpectedHours > 0 ? (totalWorkedHours / totalExpectedHours) * 100 : 0;
      
      summaryData.push({
        'Code': mappedCode,
        'Employee Name': fullName,
        'Email': email,
        'Year': results.getString('year') || "",
        'Month': results.getString('month_name') || "",
        'Year-Month': results.getString('year_month') || "",
        'Total Presents': parseFloat(results.getString('total_presents')) || 0,
        'Total Absents': parseFloat(results.getString('total_absents')) || 0,
        'Total Leaves': parseFloat(results.getString('total_leaves')) || 0,
        'Total Late Arrivals': parseFloat(results.getString('total_late_arrivals')) || 0,
        'Total Early Lefts': parseFloat(results.getString('total_early_lefts')) || 0,
        'Total Overtimes': parseFloat(results.getString('total_overtimes')) || 0,
        'Total Worked Hours': totalWorkedHours,
        'Total Expected Hours': totalExpectedHours,
        'Attendance Rate %': Math.round(attendanceRate * 100) / 100
      });
    }
    
    Logger.log(`   ✅ Created summary for ${summaryData.length} employee-month records`);
    
  } catch (e) {
    Logger.log("   ❌ Query failed: " + e.toString());
  } finally {
    if (results) results.close();
    if (stmt) stmt.close();
    if (conn) conn.close();
  }
  
  return summaryData;
}

// ========== DUMP POWER BI READY SUMMARY ==========

function dumpPowerBISummaryToSheet(data) {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var sheetName = "Attendance_PowerBI_Ready";
  var sheet = spreadsheet.getSheetByName(sheetName);
  
  if (sheet) {
    sheet.clear();
    Logger.log(`   🔄 Cleared existing sheet: ${sheetName}`);
  } else {
    sheet = spreadsheet.insertSheet(sheetName);
    Logger.log(`   📊 Created new sheet: ${sheetName}`);
  }
  
  if (!data || data.length === 0) {
    sheet.appendRow(["No data found"]);
    Logger.log(`   ⚠️ No summary data to write`);
    return;
  }
  
  var headers = Object.keys(data[0]);
  sheet.appendRow(headers);
  sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  sheet.setFrozenRows(1);
  
  var rowsToWrite = [];
  for (var i = 0; i < data.length; i++) {
    var rowData = [];
    for (var j = 0; j < headers.length; j++) {
      rowData.push(data[i][headers[j]] !== undefined ? data[i][headers[j]] : "");
    }
    rowsToWrite.push(rowData);
  }
  
  if (rowsToWrite.length > 0) {
    sheet.getRange(2, 1, rowsToWrite.length, headers.length).setValues(rowsToWrite);
    sheet.autoResizeColumns(1, headers.length);
  }
  
  Logger.log(`   ✅ Wrote ${data.length} rows to ${sheetName}`);
}

// ========== MAIN FUNCTION - FETCH AND DUMP ALL FORMATS ==========

function fetchAndDumpAllData() {
  Logger.log("=".repeat(80));
  Logger.log("🚀 FETCHING AND DUMPING ALL DATA FORMATS");
  Logger.log("=".repeat(80));
  
  // Fetch and dump unpivoted/long format attendance (best for Power BI)
  Logger.log("\n📥 Step 1: Creating unpivoted attendance data (long format)...");
  var longAttendanceData = fetchAndTransformAttendanceData();
  dumpUnpivotedAttendanceToSheet(longAttendanceData);
  
  // Fetch and dump allocations
  Logger.log("\n📥 Step 2: Fetching allocations data...");
  var allocationsData = fetchAllocationsData();
  dumpAllocationsToSheet(allocationsData);
  
  // Fetch and dump Power BI ready summary
  Logger.log("\n📥 Step 3: Creating Power BI ready summary...");
  var powerBISummary = createPowerBIAttendanceSummary();
  dumpPowerBISummaryToSheet(powerBISummary);
  
  Logger.log("\n" + "=".repeat(80));
  Logger.log("✅ ALL DATA DUMP COMPLETED SUCCESSFULLY!");
  Logger.log("=".repeat(80));
  Logger.log("\n📊 Generated Sheets:");
  Logger.log("   1. Attendance_Long_Format - Unpivoted data (each metric as a row)");
  Logger.log("   2. Allocations - Project allocation data");
  Logger.log("   3. Attendance_PowerBI_Ready - Summarized by employee-month");
  Logger.log("\n💡 For Power BI: Use 'Attendance_Long_Format' sheet for maximum flexibility");
}

// ========== RUN THIS FUNCTION ==========

function runPostgresDump() {
  fetchAndDumpAllData();
}

// ========== HELPER FUNCTION TO CHECK CONFIGURATION ==========

function checkConfiguration() {
  Logger.log("=".repeat(80));
  Logger.log("🔍 CHECKING SCRIPT PROPERTIES CONFIGURATION");
  Logger.log("=".repeat(80));
  
  var config = getPGConfig();
  
  Logger.log("\n📋 Current Configuration:");
  Logger.log(`   host: ${config.host ? '✅ Set' : '❌ Missing'}`);
  Logger.log(`   port: ${config.port ? '✅ Set' : '❌ Missing'}`);
  Logger.log(`   database: ${config.database ? '✅ Set' : '❌ Missing'}`);
  Logger.log(`   user: ${config.user ? '✅ Set' : '❌ Missing'}`);
  Logger.log(`   password: ${config.password ? '✅ Set' : '❌ Missing'}`);
  
  if (config.host && config.database && config.user && config.password) {
    Logger.log("\n✅ All required properties are set!");
    
    Logger.log("\n🔌 Testing database connection...");
    var conn = getPostgresConnection();
    if (conn) {
      Logger.log("✅ Connection successful!");
      conn.close();
    } else {
      Logger.log("❌ Connection failed!");
    }
  } else {
    Logger.log("\n⚠️ Some properties are missing. Please add them in:");
    Logger.log("   File → Project Properties → Script Properties");
  }
  
  Logger.log("\n" + "=".repeat(80));
}

// ========== VERIFY EMAIL CONFIG SHEET ==========

function verifyEmailConfigSheet() {
  Logger.log("=".repeat(80));
  Logger.log("🔍 VERIFYING EMAIL CONFIGURATION SHEET");
  Logger.log("=".repeat(80));
  
  var mapping = getEmailNameMapping();
  var nameMap = mapping.nameMap;
  var codeMap = mapping.codeMap;
  
  if (Object.keys(nameMap).length > 0) {
    Logger.log(`\n✅ Found ${Object.keys(nameMap).length / 2} email-to-name mappings`);
    Logger.log("\n📋 First 5 mappings (Email → Name):");
    
    var count = 0;
    for (var email in nameMap) {
      if (count >= 10) break; // Show first 10 (including lowercase versions)
      if (email.indexOf('@') > -1 && email === email.toLowerCase()) {
        var code = codeMap[email] || "N/A";
        Logger.log(`   ${email} → ${nameMap[email]} (Code: ${code})`);
        count++;
      }
    }
    
    // Test with actual emails
    Logger.log("\n🧪 Testing email lookup:");
    var testEmails = [
      "abdullah.sohail@clustox.com",
      "ahsan.ejaz@clustox.com",
      "nonexistent@clustox.com"
    ];
    
    for (var i = 0; i < testEmails.length; i++) {
      var testEmail = testEmails[i];
      var name = getNameFromEmail(testEmail, mapping);
      Logger.log(`   "${testEmail}" → "${name}"`);
    }
  } else {
    Logger.log("\n⚠️ No data found in Emp_email_config sheet");
    Logger.log("   Please create a sheet named 'Emp_email_config' with columns:");
    Logger.log("   Column A: Code");
    Logger.log("   Column B: Name");
    Logger.log("   Column C: Email");
  }
  
  Logger.log("\n" + "=".repeat(80));
}
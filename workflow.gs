/**
 * 3SVK AI Automation & Workflow Engineering Screening
 * Custom Mini-ETL Pipeline with Menu Controls, Smart Validation & Audit Logging
 */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('⚡ 3SVK Workflow')
    .addItem('1. Load / Reset Sample Data', 'setupSampleData')
    .addItem('2. Run Data Cleaning Pipeline', 'runAutomationPipeline')
    .addToUi();
}

function setupSampleData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let rawSheet = ss.getSheetByName('Raw_Data');
  if (!rawSheet) {
    rawSheet = ss.insertSheet('Raw_Data', 0);
  }
  rawSheet.clear();

  const sampleData = [
    ['Full Name', 'Email', 'College', 'Source'],
    ['ravi kumar ', 'ravi.k@example.com', 'ABC Engineering College ', 'AICTE Portal'],
    ['Priya Sharma', 'PRIYA.S@EXAMPLE.COM', 'XYZ Institute of Tech', 'Website'],
    ['ravi kumar ', 'ravi.k@example.com', 'ABC Engineering College ', 'AICTE Portal'],
    ['Ananya Rao', '', 'MNO University', 'LinkedIn'],
    ['Karthik Nair', 'karthik.n@example.com', '', 'AICTE Portal']
  ];

  rawSheet.getRange(1, 1, sampleData.length, 4).setValues(sampleData);
  rawSheet.getRange('A1:D1').setFontWeight('bold').setBackground('#1a73e8').setFontColor('#ffffff');
  rawSheet.autoResizeColumns(1, 4);

  createHowToRunTab(ss);
  ss.toast('Sample Data & How_To_Run tab created!', '✅ Step 1 Complete', 4);
}

function runAutomationPipeline() {
  const startTime = new Date();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const rawSheet = ss.getSheetByName('Raw_Data');

  if (!rawSheet) {
    setupSampleData();
  }

  const data = ss.getSheetByName('Raw_Data').getDataRange().getValues();
  if (data.length <= 1) return;

  const headers = ['Full Name', 'Email', 'College', 'Source', 'Validation Status', 'Diagnostic Note'];
  const cleanRows = [];
  const reviewRows = [];
  const seenKeys = new Set();
  const sourceStats = {};

  let validCount = 0;
  let duplicateCount = 0;
  let incompleteCount = 0;

  for (let i = 1; i < data.length; i++) {
    let [rawName, rawEmail, rawCollege, rawSource] = data[i];

    const name = toTitleCase(cleanSpace(rawName));
    const email = cleanSpace(rawEmail).toLowerCase();
    const college = cleanCollegeCase(cleanSpace(rawCollege));
    const source = cleanSpace(rawSource) || 'Unknown';

    if (!sourceStats[source]) sourceStats[source] = { total: 0, valid: 0 };
    sourceStats[source].total++;

    const missingFields = [];
    if (!name) missingFields.push('Full Name');
    if (!email) missingFields.push('Email');
    if (!college) missingFields.push('College');
    if (!rawSource) missingFields.push('Source');

    const emailRegex = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
    const isEmailValid = email ? emailRegex.test(email) : true;
    const uniqueKey = `${name.toLowerCase()}|${email}|${college.toLowerCase()}`;

    if (missingFields.length > 0 || !isEmailValid) {
      incompleteCount++;
      const reason = missingFields.length > 0
        ? `Missing: ${missingFields.join(', ')}`
        : 'Invalid Email Format';
      reviewRows.push([name || '(Blank)', email || '(Blank)', college || '(Blank)', source, 'INCOMPLETE', reason]);
    } else if (seenKeys.has(uniqueKey)) {
      duplicateCount++;
      reviewRows.push([name, email, college, source, 'DUPLICATE', 'Exact match found in earlier row']);
    } else {
      seenKeys.add(uniqueKey);
      validCount++;
      sourceStats[source].valid++;
      cleanRows.push([name, email, college, source, 'VALID', 'Passed all quality checks']);
    }
  }

  writeOutputTab(ss, 'Clean_List', headers, cleanRows, '#0f9d58');
  writeOutputTab(ss, 'Review_Needed', headers, reviewRows, '#db4437');
  buildSummaryTab(ss, data.length - 1, validCount, duplicateCount, incompleteCount, sourceStats);

  const durationMs = new Date() - startTime;
  logExecution(ss, data.length - 1, validCount, reviewRows.length, durationMs);
  ss.toast(`Valid: ${validCount} | Duplicate: ${duplicateCount} | Incomplete: ${incompleteCount}`, '🚀 Pipeline Completed', 5);
}

function writeOutputTab(ss, sheetName, headers, rows, headerColor) {
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) sheet = ss.insertSheet(sheetName);
  sheet.clear();

  sheet.getRange(1, 1, 1, headers.length).setValues([headers])
    .setFontWeight('bold')
    .setBackground(headerColor)
    .setFontColor('#ffffff');

  if (rows.length > 0) {
    sheet.getRange(2, 1, rows.length, headers.length).setValues(rows);
  }
  sheet.setFrozenRows(1);
  sheet.autoResizeColumns(1, headers.length);
}

function buildSummaryTab(ss, total, valid, duplicate, incomplete, sourceStats) {
  let sheet = ss.getSheetByName('Summary');
  if (!sheet) sheet = ss.insertSheet('Summary');
  sheet.clear();

  const summaryRows = [
    ['📊 3SVK DATA PIPELINE SUMMARY', ''],
    ['Metric', 'Count'],
    ['Total Raw Records', total],
    ['✅ Valid Records (Clean_List)', valid],
    ['⚠️ Duplicate Records', duplicate],
    ['❌ Incomplete Records', incomplete],
    ['Data Quality Score (%)', total > 0 ? ((valid / total) * 100).toFixed(1) + '%' : '0%'],
    ['', ''],
    ['📌 SOURCE BREAKDOWN', 'Valid / Total']
  ];

  Object.keys(sourceStats).forEach(src => {
    summaryRows.push([src, `${sourceStats[src].valid} / ${sourceStats[src].total}`]);
  });

  sheet.getRange(1, 1, summaryRows.length, 2).setValues(summaryRows);
  sheet.getRange('A1:B1').setFontWeight('bold').setFontSize(12).setBackground('#202124').setFontColor('#ffffff');
  sheet.getRange('A2:B2').setFontWeight('bold').setBackground('#e8eaed');
  sheet.getRange('A9:B9').setFontWeight('bold').setBackground('#e8eaed');
  sheet.autoResizeColumns(1, 2);
}

function createHowToRunTab(ss) {
  let sheet = ss.getSheetByName('How_To_Run');
  if (!sheet) sheet = ss.insertSheet('How_To_Run');
  sheet.clear();

  const guide = [
    ['📘 HOW TO RUN THIS AUTOMATION WORKFLOW'],
    ['Step 1: Open the "Raw_Data" tab to view or paste incoming applicant records.'],
    ['Step 2: Click "⚡ 3SVK Workflow" in the top menu bar -> "2. Run Data Cleaning Pipeline".'],
    ['Step 3: Check "Clean_List" for standardized, deduplicated valid records.'],
    ['Step 4: Check "Review_Needed" for flagged DUPLICATE and INCOMPLETE rows with diagnostic notes.'],
    ['Step 5: View "Summary" for KPIs and "Audit_Log" for run timestamps.'],
    ['Note: If prompted on first run, click Continue -> Advanced -> Go to Project -> Allow.']
  ];

  sheet.getRange(1, 1, guide.length, 1).setValues(guide);
  sheet.getRange('A1').setFontWeight('bold').setFontSize(12).setBackground('#1a73e8').setFontColor('#ffffff');
  sheet.autoResizeColumn(1);
}

function logExecution(ss, total, valid, flagged, durationMs) {
  let logSheet = ss.getSheetByName('Audit_Log');
  if (!logSheet) {
    logSheet = ss.insertSheet('Audit_Log');
    logSheet.appendRow(['Run Timestamp', 'Total Processed', 'Clean Rows', 'Flagged Rows', 'Execution Time (ms)']);
    logSheet.getRange('A1:E1').setFontWeight('bold').setBackground('#5f6368').setFontColor('#ffffff');
  }
  logSheet.appendRow([new Date().toLocaleString(), total, valid, flagged, durationMs]);
  logSheet.autoResizeColumns(1, 5);
}

function cleanSpace(val) {
  return String(val || '').replace(/\s+/g, ' ').trim();
}

function toTitleCase(str) {
  return str.toLowerCase().replace(/\b\w/g, char => char.toUpperCase());
}

function cleanCollegeCase(str) {
  const acronyms = ['ABC', 'XYZ', 'MNO', 'AICTE', 'IIT', 'NIT', 'IIIT'];
  return str.split(' ').map(word => {
    const upper = word.toUpperCase();
    if (acronyms.includes(upper)) return upper;
    if (['of', 'and', 'in', 'the'].includes(word.toLowerCase())) return word.toLowerCase();
    return word.charAt(0).toUpperCase() + word.slice(1).toLowerCase();
  }).join(' ');
}

/**
 * NTK Daily Work Hub - Tab 11: Teacher Recommendation Lists
 * Generates shared multi-tab Recommendation List Google Sheets:
 *   - Tab 1: Master Summary (protected read-only + amber instruction banner + live QUERY)
 *   - Tab 2: Completion Tracker (protected read-only + live counts + Super Intensive + ES Follow Up)
 *   - Tabs 3..N: 1 editable tab per teacher with Student ID, Student Name, Recommendation,
 *                Super Intensive? (checkbox), Comment, ES Follow Up (checkbox), plus 30 extra blank rows
 * Supports optional KLN Student Base pre-fill by criteria, Drive folder filing, Email Dispatch
 * with direct #gid links, Global Test Mode guard, and a searchable Lists Directory.
 */

const RL_PROP_CONFIG = 'RL_CONFIG';
const RL_PROP_DIRECTORY = 'RL_DIRECTORY';
const RL_PROP_SENT_LOG = 'RL_SENT_LOG';
const RL_DEFAULT_FOLDER_NAME = 'NTK Recommendation Lists';

const RL_DEFAULT_HEADERS = [
  'Teacher',
  'Student ID',
  'Student Name',
  'Recommendation',
  'Super Intensive?',
  'Comment',
  'ES Follow Up'
];

const RL_DEFAULT_CONFIG = {
  ccList: 'jack.kwok@ntk.edu.hk, cynthia.lau@ntk.edu.hk, roy.leung@ntk.edu.hk, kyle.long@ntk.edu.hk, ofee.luo@ntk.edu.hk',
  deadlineIso: '',
  columnHeaders: RL_DEFAULT_HEADERS.slice(),
  subjectTemplate: '{Title} — Teacher Recommendation Input',
  bodyTemplate: [
    'Dear {Teacher},',
    '',
    'Please fill in your recommended students for {Title} by {Deadline}.',
    '',
    '{Link}',
    '',
    'You can recommend any of your students (including extra students outside the pre-filled list in the blank rows below) and tick the "Super Intensive?" checkbox for students suitable for joining the Super Intensive course.',
    '',
    'Thank you!'
  ].join('\n')
};

function rlNormalizeColumnHeaders_(arr) {
  const out = RL_DEFAULT_HEADERS.slice();
  if (Array.isArray(arr)) {
    for (let i = 0; i < RL_DEFAULT_HEADERS.length; i++) {
      const val = String(arr[i] || '').trim();
      if (val) out[i] = val;
    }
  }
  return out;
}

function rlGetConfigStore_() {
  const props = PropertiesService.getUserProperties();
  let cfg = Object.assign({}, RL_DEFAULT_CONFIG);
  const raw = props.getProperty(RL_PROP_CONFIG);
  if (raw) {
    try { cfg = Object.assign(cfg, JSON.parse(raw)); } catch (e) {}
  }
  return cfg;
}

function rlGetDirectoryStore_() {
  const raw = PropertiesService.getUserProperties().getProperty(RL_PROP_DIRECTORY);
  if (!raw) return [];
  try {
    const parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? parsed : [];
  } catch (e) {
    return [];
  }
}

function rlSaveDirectoryStore_(list) {
  PropertiesService.getUserProperties().setProperty(RL_PROP_DIRECTORY, JSON.stringify(list || []));
}

function rlGetSentLogStore_() {
  const raw = PropertiesService.getUserProperties().getProperty(RL_PROP_SENT_LOG);
  if (!raw) return {};
  try {
    const parsed = JSON.parse(raw);
    return (parsed && typeof parsed === 'object') ? parsed : {};
  } catch (e) {
    return {};
  }
}

function rlGetOrCreateTargetFolder_(isTest) {
  let rootFolder = null;
  const customUrl = typeof getRecommendationsFolderUrl_ === 'function' ? getRecommendationsFolderUrl_() : '';
  if (customUrl) {
    try {
      rootFolder = DriveApp.getFolderById(extractDriveFolderId_(customUrl));
    } catch (e) {
      rootFolder = null;
    }
  }
  if (!rootFolder) {
    const it = DriveApp.getFoldersByName(RL_DEFAULT_FOLDER_NAME);
    rootFolder = it.hasNext() ? it.next() : DriveApp.createFolder(RL_DEFAULT_FOLDER_NAME);
  }

  if (isTest) {
    const subIt = rootFolder.getFoldersByName('_TEST');
    return subIt.hasNext() ? subIt.next() : rootFolder.createFolder('_TEST');
  }
  return rootFolder;
}

/* ==================== PUBLIC STATE & CONFIG API ==================== */

function getRecommendationListState() {
  const isTest = typeof getTestMode_ === 'function' ? getTestMode_() : false;
  const allDir = rlGetDirectoryStore_();
  const visibleDir = isTest ? allDir : allDir.filter((d) => !d.isTest);
  let autoSyncEnabled = false;
  try {
    autoSyncEnabled = getRecommendationAutoSyncStatus().enabled;
  } catch (e) {}
  return {
    ok: true,
    isTest: isTest,
    autoSyncEnabled: autoSyncEnabled,
    config: rlGetConfigStore_(),
    directory: visibleDir,
    sentLog: rlGetSentLogStore_(),
    folderUrl: typeof getRecommendationsFolderUrl_ === 'function' ? getRecommendationsFolderUrl_() : ''
  };
}

function saveRecommendationListConfig(payload) {
  const nextCfg = {
    ccList: String((payload && payload.ccList) || '').trim(),
    deadlineIso: String((payload && payload.deadlineIso) || '').trim(),
    columnHeaders: rlNormalizeColumnHeaders_(payload && payload.columnHeaders),
    subjectTemplate: String((payload && payload.subjectTemplate) || RL_DEFAULT_CONFIG.subjectTemplate).trim(),
    bodyTemplate: String((payload && payload.bodyTemplate) || RL_DEFAULT_CONFIG.bodyTemplate)
  };
  PropertiesService.getUserProperties().setProperty(RL_PROP_CONFIG, JSON.stringify(nextCfg));
  return { ok: true, config: nextCfg, message: 'Recommendation List settings & column titles saved.' };
}

/* ==================== OPTIONAL STUDENT BASE PRE-FILL SCANNER ==================== */

function rlGetMonthsBetweenDates_(startIso, endIso) {
  const s = String(startIso || '').trim();
  const e = String(endIso || '').trim();
  const mStart = s.match(/^(\d{4})-(\d{2})/);
  const mEnd = e.match(/^(\d{4})-(\d{2})/);
  if (!mStart && !mEnd) return [];
  if (mStart && !mEnd) return [mStart[1] + '-' + mStart[2]];
  if (!mStart && mEnd) return [mEnd[1] + '-' + mEnd[2]];

  let y = parseInt(mStart[1], 10);
  let m = parseInt(mStart[2], 10);
  const endY = parseInt(mEnd[1], 10);
  const endM = parseInt(mEnd[2], 10);
  if (y > endY || (y === endY && m > endM)) {
    throw new Error('End Date must be on or after Start Date.');
  }

  const out = [];
  let guard = 0;
  while ((y < endY || (y === endY && m <= endM)) && guard < 24) {
    out.push(String(y) + '-' + String(m).padStart(2, '0'));
    m++;
    if (m > 12) { m = 1; y++; }
    guard++;
  }
  return out;
}

function rlScanStudentsByCriteria_(criteria) {
  const props = PropertiesService.getUserProperties();
  const sheetUrlOrId = (criteria && criteria.sheetUrlOrId) || props.getProperty('STUDENT_BASE_ID');
  if (!sheetUrlOrId) throw new Error('Please connect KLN Student Base in Tab 02 first to use Student Base pre-fill.');

  const startDate = String((criteria && criteria.startDate) || '').trim();
  const endDate = String((criteria && criteria.endDate) || '').trim();
  if (!startDate && !endDate) {
    throw new Error('Please select a Start Date and/or End Date to scan KLN Student Base.');
  }

  const lessonType = String((criteria && criteria.lessonType) || 'ALL').trim().toUpperCase();
  const keywordRaw = String((criteria && criteria.keyword) || '').trim().toLowerCase();
  const keywords = keywordRaw ? keywordRaw.split(',').map((s) => s.trim()).filter(Boolean) : [];
  const minSessions = Math.max(1, parseInt((criteria && criteria.minSessions) || '1', 10) || 1);

  const sheetId = extractStudentBaseId_(sheetUrlOrId);
  const ss = SpreadsheetApp.openById(sheetId);
  const candidateMonths = rlGetMonthsBetweenDates_(startDate, endDate);
  const tz = Session.getScriptTimeZone() || 'Asia/Hong_Kong';

  // teacherLower -> studentKey -> record
  const rawMap = {};
  const scannedTabs = [];
  const missingTabs = [];

  candidateMonths.forEach((monthTab) => {
    const sheet = ss.getSheetByName(monthTab);
    if (!sheet) {
      missingTabs.push(monthTab);
      return;
    }
    scannedTabs.push(monthTab);
    const rawData = sheet.getDataRange().getDisplayValues();
    if (rawData.length < 2) return;

    const hdrs = rawData[0].map((h) => String(h || '').trim().toLowerCase());
    const idxOf = (name) => hdrs.indexOf(name.toLowerCase());

    const iSid = idxOf('Student ID');
    const iSname = idxOf('Student Name');
    const iDate = idxOf('Date');
    const iSys = idxOf('System');
    const iSubj = idxOf('Subject');
    const iLvl = idxOf('Level');
    const iType = idxOf('Type');
    const iBill = idxOf('Bill Name');
    const iTeacher = idxOf('Teacher');
    const iSchool = idxOf('School');
    const iGrade = idxOf('Student Grade');

    if (iSname === -1 || iTeacher === -1) return;

    for (let r = 1; r < rawData.length; r++) {
      const row = rawData[r];
      const tName = String(row[iTeacher] || '').trim();
      const sName = String(row[iSname] || '').trim();
      if (!tName || !sName) continue;

      if (iDate > -1 && (startDate || endDate)) {
        const dt = formatRdDate_(row[iDate], tz);
        if (!dt) continue;
        if (startDate && dt < startDate) continue;
        if (endDate && dt > endDate) continue;
      }

      const typeStr = iType > -1 ? String(row[iType] || '').trim().toUpperCase() : '';
      if (lessonType === 'PL' && !(typeStr.indexOf('PL') > -1 && typeStr.indexOf('CO') === -1)) continue;
      if (lessonType === 'CO' && typeStr.indexOf('CO') === -1) continue;
      if (lessonType === 'PG' && typeStr.indexOf('PG') === -1) continue;

      const sys = iSys > -1 ? String(row[iSys] || '').trim() : '';
      const subj = iSubj > -1 ? String(row[iSubj] || '').trim() : '';
      const lvl = iLvl > -1 ? String(row[iLvl] || '').trim() : '';
      const bill = iBill > -1 ? String(row[iBill] || '').trim() : '';
      const sch = iSchool > -1 ? String(row[iSchool] || '').trim() : '';
      const grd = iGrade > -1 ? String(row[iGrade] || '').trim() : '';

      if (keywords.length > 0) {
        const hay = [sys, subj, lvl, bill, sch, grd, sName].join(' ').toLowerCase();
        const hit = keywords.some((kw) => hay.indexOf(kw) > -1);
        if (!hit) continue;
      }

      const sId = iSid > -1 ? String(row[iSid] || '').trim() : '';
      const tKey = tName.toLowerCase();
      const sKey = (sId || sName).toLowerCase();

      if (!rawMap[tKey]) rawMap[tKey] = {};
      if (!rawMap[tKey][sKey]) {
        rawMap[tKey][sKey] = {
          studentId: sId,
          studentName: sName,
          sessions: 0
        };
      }
      rawMap[tKey][sKey].sessions += 1;
    }
  });

  if (scannedTabs.length === 0) {
    throw new Error('No matching YYYY-MM tabs found in KLN Student Base for ' + candidateMonths.join(', ') + '.');
  }

  const byTeacher = {};
  let totalMatchedStudents = 0;
  Object.keys(rawMap).forEach((tKey) => {
    const arr = Object.keys(rawMap[tKey])
      .map((sk) => rawMap[tKey][sk])
      .filter((st) => st.sessions >= minSessions)
      .sort((a, b) => a.studentName.localeCompare(b.studentName));
    byTeacher[tKey] = arr;
    totalMatchedStudents += arr.length;
  });

  return {
    byTeacher: byTeacher,
    totalMatchedStudents: totalMatchedStudents,
    scannedTabs: scannedTabs,
    missingTabs: missingTabs
  };
}

function previewRecommendationPrefill(criteria) {
  const res = rlScanStudentsByCriteria_(criteria || {});
  const teacherCounts = {};
  const sampleByTeacher = {};
  Object.keys(res.byTeacher).forEach((tk) => {
    teacherCounts[tk] = res.byTeacher[tk].length;
    sampleByTeacher[tk] = res.byTeacher[tk].slice(0, 15);
  });
  return {
    ok: true,
    scannedTabs: res.scannedTabs,
    missingTabs: res.missingTabs,
    totalMatchedStudents: res.totalMatchedStudents,
    teacherMatchCount: Object.keys(teacherCounts).filter((k) => teacherCounts[k] > 0).length,
    teacherCounts: teacherCounts,
    sampleByTeacher: sampleByTeacher
  };
}

/* ==================== MULTI-TAB SHEET GENERATOR ==================== */

function generateRecommendationListSheet(payload) {
  const rawTitle = String((payload && payload.title) || '').trim();
  if (!rawTitle) throw new Error('Please enter a Recommendation List title (e.g. 2026-27 Easter Intensive Recommendation List).');

  const season = String((payload && payload.season) || '').trim();
  const selectedTeachers = Array.isArray(payload && payload.teachers) ? payload.teachers : [];
  if (selectedTeachers.length === 0) {
    throw new Error('Please select at least one teacher to include in the Recommendation List.');
  }

  const prefillEnabled = Boolean(payload && payload.prefillEnabled);
  let prefillMap = {};
  let prefillSummary = 'Blank template (50 rows/teacher)';
  if (prefillEnabled) {
    const scan = rlScanStudentsByCriteria_(payload.prefillCriteria || {});
    prefillMap = scan.byTeacher || {};
    prefillSummary = 'Pre-filled from ' + (scan.scannedTabs || []).join(', ') +
      ' (' + scan.totalMatchedStudents + ' students + 30 extra blank rows/teacher)';
  }

  const isTest = typeof getTestMode_ === 'function' ? getTestMode_() : false;
  const tz = Session.getScriptTimeZone() || 'Asia/Hong_Kong';
  const stamp = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm');
  const finalTitle = (isTest && rawTitle.indexOf('[TEST]') !== 0) ? ('[TEST] ' + rawTitle) : rawTitle;

  const ss = SpreadsheetApp.create(finalTitle);
  const ssUrl = ss.getUrl();
  const fileId = ss.getId();

  // Move into configured Drive folder (or _TEST subfolder when Test Mode is ON)
  let folderUrl = '';
  let folderName = RL_DEFAULT_FOLDER_NAME;
  try {
    const targetFolder = rlGetOrCreateTargetFolder_(isTest);
    DriveApp.getFileById(fileId).moveTo(targetFolder);
    folderUrl = targetFolder.getUrl();
    folderName = targetFolder.getName();
  } catch (e) {}

  const headers = rlNormalizeColumnHeaders_(payload && payload.columnHeaders);

  // Tab 1: Master Summary (reuse default Sheet1 — static synced values, ES-owned Col G, native Filter)
  const masterSheet = ss.getSheets()[0];
  masterSheet.setName('Master Summary');
  masterSheet.getRange(1, 1, 1, headers.length).merge()
    .setValue('⚠️ MASTER SUMMARY — Teachers: do NOT edit this tab (use your own name tab to enter recommendations & tick "' + headers[4] + '"). ES Team: tick "' + headers[6] + '" (Col G) directly here and use Row 2 filter arrows to sort/filter freely. | Last Synced: ' + stamp + ' HKT')
    .setBackground('#FFF8E1')
    .setFontColor('#78350F')
    .setFontWeight('bold')
    .setFontSize(10)
    .setWrap(true)
    .setVerticalAlignment('middle');
  masterSheet.setRowHeight(1, 40);

  masterSheet.getRange(2, 1, 1, headers.length)
    .setValues([headers])
    .setFontWeight('bold')
    .setBackground('#A60B2B')
    .setFontColor('#FFFFFF');
  masterSheet.setFrozenRows(2);

  // Tab 2: Completion Tracker
  const trackerSheet = ss.insertSheet('Completion Tracker');
  const trackerHeaders = [
    headers[0], 'Direct Tab Link', 'Students Recommended',
    headers[4], headers[6] + ' Done', 'Pending ' + headers[6], 'Status'
  ];
  trackerSheet.getRange(1, 1, 1, trackerHeaders.length)
    .setValues([trackerHeaders])
    .setFontWeight('bold')
    .setBackground('#18181B')
    .setFontColor('#FFFFFF');
  trackerSheet.setFrozenRows(1);

  // Sort teachers cleanly
  const cleanTeachers = selectedTeachers
    .map((t) => ({
      fullName: String(t.fullName || t.name || '').trim(),
      firstName: String(t.firstName || '').trim() || String(t.fullName || t.name || '').trim().split(/\s+/)[0],
      email: String(t.email || '').trim().toLowerCase()
    }))
    .filter((t) => Boolean(t.fullName))
    .sort((a, b) => a.fullName.localeCompare(b.fullName));

  const teacherLinks = {};
  const trackerRows = [];
  const usedTabNames = { 'Master Summary': true, 'Completion Tracker': true };
  const teacherEmails = [];

  cleanTeachers.forEach((tInfo, idx) => {
    const tName = tInfo.fullName;
    if (tInfo.email && tInfo.email.indexOf('@') > -1) teacherEmails.push(tInfo.email);

    let tabName = sanitizeSheetTabName_(tName);
    let suffix = 2;
    while (usedTabNames[tabName]) {
      tabName = sanitizeSheetTabName_(tName + ' ' + suffix);
      suffix++;
    }
    usedTabNames[tabName] = true;

    const tSheet = ss.insertSheet(tabName);
    tSheet.getRange(1, 1, 1, headers.length)
      .setValues([headers])
      .setFontWeight('bold')
      .setBackground('#A60B2B')
      .setFontColor('#FFFFFF');
    tSheet.setFrozenRows(1);

    // Match pre-filled students (exact fullName or firstName fallback)
    const matchedStudents = prefillEnabled
      ? (prefillMap[tName.toLowerCase()] || prefillMap[tInfo.firstName.toLowerCase()] || [])
      : [];
    const extraBlankRows = prefillEnabled ? 30 : 50;
    const totalDataRows = matchedStudents.length + extraBlankRows;

    const safeTeacherStr = tName.replace(/"/g, '""');
    const rowValues = [];
    for (let i = 0; i < totalDataRows; i++) {
      const sheetRow = i + 2;
      const stu = i < matchedStudents.length ? matchedStudents[i] : null;
      const teacherFormula = '=IF(COUNTA(B' + sheetRow + ':C' + sheetRow + ')>0,"' + safeTeacherStr + '","")';
      // Column G on teacher tabs is a read-only reference synced back from ES-owned Master Summary Col G
      const esRefFormula = '=IF(COUNTA(B' + sheetRow + ':C' + sheetRow + ')=0, FALSE, IFERROR(INDEX(\'Master Summary\'!$G$3:$G, MATCH(A' + sheetRow + '&"|"&IF(B' + sheetRow + '<>"",B' + sheetRow + ',C' + sheetRow + '), INDEX(\'Master Summary\'!$A$3:$A&"|"&IF(\'Master Summary\'!$B$3:$B<>"",\'Master Summary\'!$B$3:$B,\'Master Summary\'!$C$3:$C)), 0)), FALSE))';
      rowValues.push([
        teacherFormula,
        stu ? stu.studentId : '',
        stu ? stu.studentName : '',
        '',
        false,
        '',
        esRefFormula
      ]);
    }

    if (totalDataRows > 0) {
      tSheet.getRange(2, 1, totalDataRows, headers.length).setValues(rowValues);
      // Insert real Google Sheets checkboxes on Super Intensive? (Col E) & ES Follow Up reference (Col G)
      tSheet.getRange(2, 5, totalDataRows, 1).insertCheckboxes().setHorizontalAlignment('center');
      tSheet.getRange(2, 7, totalDataRows, 1).insertCheckboxes().setHorizontalAlignment('center');
      // Soft tint on Teacher input columns (D:F) and read-only ES Follow Up ref (G)
      tSheet.getRange(2, 4, totalDataRows, 3).setBackground('#FFFBEB').setWrap(true);
      tSheet.getRange(2, 7, totalDataRows, 1).setBackground('#EFF6FF');
      // Visually separate extra blank rows when pre-filled so teachers know they can add outside-base students
      if (prefillEnabled && matchedStudents.length > 0) {
        const dividerRow = matchedStudents.length + 2;
        tSheet.getRange(dividerRow, 1, 1, headers.length)
          .setBorder(true, null, null, null, null, null, '#A60B2B', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
        tSheet.getRange(dividerRow, 2).setNote('Add extra students outside the pre-filled Student Base list starting here.');
      }
    }

    tSheet.setColumnWidth(1, 125);
    tSheet.setColumnWidth(2, 100);
    tSheet.setColumnWidth(3, 175);
    tSheet.setColumnWidth(4, 210);
    tSheet.setColumnWidth(5, 118);
    tSheet.setColumnWidth(6, 320);
    tSheet.setColumnWidth(7, 105);

    const gidUrl = ssUrl + '#gid=' + tSheet.getSheetId();
    teacherLinks[tName] = gidUrl;
    if (tInfo.email) teacherLinks[tInfo.email] = gidUrl;

    const escapedTab = tabName.replace(/'/g, "''");
    const rowNum = idx + 2;
    const recCountFormula = prefillEnabled
      ? "=ARRAYFORMULA(SUM(N((LEN('" + escapedTab + "'!D2:D)>0)+(LEN('" + escapedTab + "'!F2:F)>0)+('" + escapedTab + "'!E2:E=TRUE)>0)))"
      : "=COUNTA('" + escapedTab + "'!C2:C)";

    trackerRows.push([
      tName,
      '=HYPERLINK("' + gidUrl + '", "Open ' + tabName.replace(/"/g, '') + ' Tab")',
      recCountFormula,
      "=COUNTIF('" + escapedTab + "'!E2:E, TRUE)",
      "=COUNTIFS('Master Summary'!$A$3:$A, A" + rowNum + ", 'Master Summary'!$G$3:$G, TRUE)",
      '=MAX(0, C' + rowNum + '-E' + rowNum + ')',
      '=IF(C' + rowNum + '>0, "Submitted ("&C' + rowNum + '&")", "Not Started")'
    ]);
  });

  masterSheet.setColumnWidth(1, 130);
  masterSheet.setColumnWidth(2, 100);
  masterSheet.setColumnWidth(3, 175);
  masterSheet.setColumnWidth(4, 210);
  masterSheet.setColumnWidth(5, 118);
  masterSheet.setColumnWidth(6, 320);
  masterSheet.setColumnWidth(7, 105);

  // Wire Completion Tracker rows + Total row + conditional formatting
  if (trackerRows.length > 0) {
    trackerSheet.getRange(2, 1, trackerRows.length, trackerHeaders.length).setValues(trackerRows);
    const totalRowIdx = trackerRows.length + 2;
    trackerSheet.getRange(totalRowIdx, 1, 1, trackerHeaders.length).setValues([[
      'TOTAL',
      '',
      '=SUM(C2:C' + (totalRowIdx - 1) + ')',
      '=SUM(D2:D' + (totalRowIdx - 1) + ')',
      '=SUM(E2:E' + (totalRowIdx - 1) + ')',
      '=SUM(F2:F' + (totalRowIdx - 1) + ')',
      ''
    ]]).setFontWeight('bold').setBackground('#F3F4F6');

    const statusRange = trackerSheet.getRange(2, 7, trackerRows.length, 1);
    const ruleDone = SpreadsheetApp.newConditionalFormatRule()
      .whenTextContains('Submitted').setBackground('#C6EFCE').setFontColor('#006100').setRanges([statusRange]).build();
    const ruleNone = SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo('Not Started').setBackground('#FFC7CE').setFontColor('#9C0006').setRanges([statusRange]).build();
    trackerSheet.setConditionalFormatRules([ruleDone, ruleNone]);
  }
  trackerSheet.autoResizeColumns(1, trackerHeaders.length);

  // Share as Editor with selected Teachers + all ES Team members (guarded by Global Test Mode)
  const esEmails = getStaffDirectoryStore_()
    .filter((s) => s.group === 'ES Team' && s.email && String(s.email).indexOf('@') > -1)
    .map((s) => String(s.email).trim().toLowerCase())
    .sort();
  const combinedEmails = Array.from(new Set(teacherEmails.concat(esEmails)));
  const shareRes = shareHubSpreadsheet_(ss, combinedEmails);

  // Populate Master Summary with static synced rows, checkboxes & native Filter
  SpreadsheetApp.flush();
  const syncRes = syncRecommendationListMaster(fileId);

  // Protect Master Summary (Owner + ES Team can edit Col G & sort/filter; Teachers read-only)
  // Protect Completion Tracker (Owner-only read-only)
  rlApplyMasterAndTrackerProtections_(masterSheet, trackerSheet, shareRes.isTest ? [] : esEmails);

  // Register in Recommendation Lists Directory
  const record = {
    id: 'rl_' + new Date().getTime(),
    title: finalTitle,
    season: season || 'General',
    url: ssUrl,
    fileId: fileId,
    folderUrl: folderUrl,
    folderName: folderName,
    createdAt: stamp,
    lastSyncedAt: syncRes.syncedAt || stamp,
    lastSyncedRowCount: syncRes.rowCount || 0,
    prefillSummary: prefillSummary,
    teacherCount: cleanTeachers.length,
    teachers: cleanTeachers,
    teacherLinks: teacherLinks,
    sharedTeachers: teacherEmails,
    sharedEs: esEmails,
    isTest: shareRes.isTest
  };

  const dir = rlGetDirectoryStore_();
  dir.unshift(record);
  rlSaveDirectoryStore_(dir);

  const visibleDir = isTest ? dir : dir.filter((d) => !d.isTest);
  const shareSummary = shareRes.isTest
    ? ('TEST MODE: Sharing blocked. Intended editors: ' + teacherEmails.length + ' teacher(s) + ' + esEmails.length + ' ES.')
    : ('Shared as Editor with ' + teacherEmails.length + ' teacher(s) + ' + esEmails.length + ' ES.');

  return {
    ok: true,
    isTest: shareRes.isTest,
    record: record,
    directory: visibleDir,
    message: 'Created "' + finalTitle + '" (' + cleanTeachers.length + ' teacher tabs + protected Master Summary & Completion Tracker). ' + shareSummary
  };
}

/* ==================== EMAIL DISPATCHER ==================== */

function sendRecommendationListEmails(payload) {
  const listId = String((payload && payload.listId) || '').trim();
  const items = Array.isArray(payload && payload.items) ? payload.items : [];
  if (!listId || items.length === 0) throw new Error('No teachers selected to email.');

  const ccList = String((payload && payload.ccList) || '').trim();
  const tz = Session.getScriptTimeZone() || 'Asia/Hong_Kong';
  const timestamp = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm');
  const isTestMode = getTestMode_();

  const sentLog = rlGetSentLogStore_();
  if (!sentLog[listId]) sentLog[listId] = {};

  let sentCount = 0;
  let skippedCount = 0;
  const results = [];

  items.forEach((item) => {
    const toEmail = String(item.email || '').trim();
    if (!toEmail || toEmail.indexOf('@') === -1) {
      skippedCount++;
      results.push({ teacher: item.teacher, ok: false, status: 'Skipped: No email', isTest: isTestMode });
      return;
    }

    const linkUrl = String(item.link || '').trim();
    const linkHtml = linkUrl
      ? '<a href="' + linkUrl + '" style="color:#A60B2B; font-weight:bold;">Open Your Recommendation List Tab</a>'
      : '';

    const bodyHtml = escapeHtmlServer_(item.body || '')
      .replace(/\{Link\}/g, linkHtml)
      .replace(/\n{3,}/g, '\n\n')
      .replace(/\n/g, '<br>');

    const mailOptions = {
      to: toEmail,
      subject: String(item.subject || '').trim(),
      htmlBody: `
        <div style="font-family:Arial,sans-serif;color:#1f2937;line-height:1.6;font-size:13.5px;">
          <p>${bodyHtml}</p>
          <p style="font-size:11px;color:#6b7280;margin-top:16px;">NTK Recommendation List | Sent: ${timestamp}</p>
        </div>`
    };
    if (ccList) mailOptions.cc = ccList;

    try {
      const sendRes = sendHubEmail_(mailOptions);
      const statusText = sendRes.isTest ? ('Test Sent: ' + timestamp) : ('Sent: ' + timestamp);
      if (!sendRes.isTest) {
        sentLog[listId][item.teacher] = statusText;
      }
      sentCount++;
      results.push({ teacher: item.teacher, ok: true, status: statusText, isTest: sendRes.isTest });
    } catch (err) {
      skippedCount++;
      results.push({ teacher: item.teacher, ok: false, status: 'Error: ' + (err.message || 'Send failed'), isTest: isTestMode });
    }
  });

  if (!isTestMode) {
    PropertiesService.getUserProperties().setProperty(RL_PROP_SENT_LOG, JSON.stringify(sentLog));
  }

  return {
    ok: true,
    isTest: isTestMode,
    sentCount: sentCount,
    skippedCount: skippedCount,
    results: results,
    sentLog: sentLog
  };
}

/* ==================== DIRECTORY SYNC & TRASH ==================== */

function listRecommendationDirectory() {
  const isTest = typeof getTestMode_ === 'function' ? getTestMode_() : false;
  const dir = rlGetDirectoryStore_();
  let changed = false;

  // Verify Drive existence/name cleanly without failing on single inaccessible file
  const kept = [];
  dir.forEach((entry) => {
    if (!entry || !entry.fileId) { kept.push(entry); return; }
    try {
      const f = DriveApp.getFileById(entry.fileId);
      if (f.isTrashed()) {
        changed = true;
        return;
      }
      const liveName = f.getName();
      if (liveName && liveName !== entry.title) {
        entry.title = liveName;
        changed = true;
      }
      kept.push(entry);
    } catch (e) {
      kept.push(entry);
    }
  });

  if (changed) rlSaveDirectoryStore_(kept);

  const visible = isTest ? kept : kept.filter((d) => !d.isTest);
  return {
    ok: true,
    isTest: isTest,
    directory: visible
  };
}

function trashRecommendationList(listId) {
  const id = String(listId || '').trim();
  if (!id) throw new Error('Missing list ID.');
  const isTest = typeof getTestMode_ === 'function' ? getTestMode_() : false;
  const dir = rlGetDirectoryStore_();
  const target = dir.find((d) => d.id === id);
  if (!target) throw new Error('Recommendation list not found in directory.');

  if (isTest && !target.isTest) {
    throw new Error('Blocked in Test Mode: live Recommendation Lists cannot be trashed while Test Mode is ON.');
  }

  if (target.fileId) {
    try {
      DriveApp.getFileById(target.fileId).setTrashed(true);
    } catch (e) {}
  }

  const nextDir = dir.filter((d) => d.id !== id);
  rlSaveDirectoryStore_(nextDir);
  const visible = isTest ? nextDir : nextDir.filter((d) => !d.isTest);
  return {
    ok: true,
    directory: visible,
    message: 'Moved "' + target.title + '" to Drive Trash and removed from Directory.'
  };
}

/* ==================== KEYED MASTER SUMMARY SYNC & AUTO-SYNC TRIGGER (v0.44) ==================== */

const RL_AUTO_SYNC_HANDLER = 'rlSyncAllActiveMasters';

function rlMakeSyncKey_(teacher, studentId, studentName) {
  const t = String(teacher || '').trim().toLowerCase();
  const sid = String(studentId || '').trim().toLowerCase();
  const sname = String(studentName || '').trim().toLowerCase();
  return t + '|' + (sid || sname);
}

function rlApplyMasterAndTrackerProtections_(masterSheet, trackerSheet, esEmails) {
  try {
    const owner = Session.getEffectiveUser();
    const ownerEmail = String(owner.getEmail() || '').trim().toLowerCase();
    const allowedEs = Array.isArray(esEmails)
      ? esEmails.map((e) => String(e || '').trim().toLowerCase()).filter((e) => e && e.indexOf('@') > -1)
      : [];

    // Master Summary: Owner + ES Team can edit (Col G + Sort/Filter); Teachers blocked (read-only)
    if (masterSheet) {
      const existingProts = masterSheet.getProtections(SpreadsheetApp.ProtectionType.SHEET);
      existingProts.forEach((p) => { try { p.remove(); } catch (e) {} });
      const mProt = masterSheet.protect().setDescription('ES Team & Owner only — teachers please fill in your own tab');
      mProt.addEditor(owner);
      const currentEditors = mProt.getEditors();
      const removeList = currentEditors.filter((u) => {
        const em = String(u.getEmail() || '').trim().toLowerCase();
        return em !== ownerEmail && allowedEs.indexOf(em) === -1;
      });
      if (removeList.length > 0) mProt.removeEditors(removeList);
      if (allowedEs.length > 0) {
        try { mProt.addEditors(allowedEs); } catch (e) {
          allowedEs.forEach((em) => { try { mProt.addEditor(em); } catch (e2) {} });
        }
      }
      if (mProt.canDomainEdit()) mProt.setDomainEdit(false);
    }

    // Completion Tracker: Owner-only read-only
    if (trackerSheet) {
      const existingTProts = trackerSheet.getProtections(SpreadsheetApp.ProtectionType.SHEET);
      existingTProts.forEach((p) => { try { p.remove(); } catch (e) {} });
      const tProt = trackerSheet.protect().setDescription('Read-only summary — teachers please fill in your own tab');
      tProt.addEditor(owner);
      tProt.removeEditors(tProt.getEditors());
      if (tProt.canDomainEdit()) tProt.setDomainEdit(false);
    }
  } catch (e) {}
}

/**
 * Syncs all teacher tabs into a static, natively sortable Master Summary while preserving
 * ES-owned Column G (ES Follow Up) and existing row sort order. Also retroactively migrates
 * legacy =QUERY sheets and updates Completion Tracker Column E formulas to COUNTIFS on Master Summary.
 */
function syncRecommendationListMaster(fileId) {
  const id = String(fileId || '').trim();
  if (!id) throw new Error('Missing Recommendation List fileId.');

  const ss = SpreadsheetApp.openById(id);
  const masterSheet = ss.getSheetByName('Master Summary');
  if (!masterSheet) throw new Error('Sheet "Master Summary" not found in this spreadsheet.');

  const trackerSheet = ss.getSheetByName('Completion Tracker');
  const tz = Session.getScriptTimeZone() || 'Asia/Hong_Kong';
  const syncedAt = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm');

  // Read headers from Row 2 (fallback to defaults)
  const rawHdrs = masterSheet.getRange(2, 1, 1, 7).getDisplayValues()[0];
  const headers = rlNormalizeColumnHeaders_(rawHdrs);

  // 1. Check if Master Summary!A3 still has legacy =QUERY or =LET formula
  const a3Formula = String(masterSheet.getRange('A3').getFormula() || '').trim().toUpperCase();
  const isLegacyQuery = a3Formula.indexOf('=QUERY') === 0 || a3Formula.indexOf('=LET') === 0;

  const existingOrder = [];
  const existingMap = {};

  if (isLegacyQuery) {
    // Clear legacy formula & migrate cleanly
    const lastR = masterSheet.getLastRow();
    if (lastR >= 3) {
      masterSheet.getRange(3, 1, lastR - 2, 7).clearContent();
    }
  } else {
    const lastR = masterSheet.getLastRow();
    if (lastR >= 3) {
      const existingVals = masterSheet.getRange(3, 1, lastR - 2, 7).getValues();
      existingVals.forEach((row) => {
        const t = String(row[0] || '').trim();
        const sid = String(row[1] || '').trim();
        const sname = String(row[2] || '').trim();
        if (!t && !sid && !sname) return;
        const key = rlMakeSyncKey_(t, sid, sname);
        if (!existingMap[key]) {
          existingOrder.push(key);
          existingMap[key] = {
            row: [t, sid, sname, row[3] || '', row[4] === true, row[5] || '', row[6] === true],
            esChecked: row[6] === true
          };
        } else if (row[6] === true) {
          existingMap[key].esChecked = true;
          existingMap[key].row[6] = true;
        }
      });
    }
  }

  // 2. Scan all teacher tabs (every tab except Master Summary & Completion Tracker)
  const teacherRowsMap = {};
  const teacherRowsOrder = [];
  const allSheets = ss.getSheets();

  allSheets.forEach((sh) => {
    const shName = sh.getName();
    if (shName === 'Master Summary' || shName === 'Completion Tracker') return;
    const lastR = sh.getLastRow();
    if (lastR < 2) return;

    const vals = sh.getRange(2, 1, lastR - 1, 6).getValues();
    vals.forEach((r) => {
      const rawT = String(r[0] || '').trim();
      const sid = String(r[1] || '').trim();
      const sname = String(r[2] || '').trim();
      if (!rawT && !sid && !sname) return;
      const teacherName = rawT || shName;
      const key = rlMakeSyncKey_(teacherName, sid, sname);
      const data6 = [
        teacherName,
        sid,
        sname,
        r[3] !== null && r[3] !== undefined ? r[3] : '',
        r[4] === true,
        r[5] !== null && r[5] !== undefined ? r[5] : ''
      ];
      if (!teacherRowsMap[key]) {
        teacherRowsMap[key] = data6;
        teacherRowsOrder.push(key);
      } else {
        teacherRowsMap[key] = data6;
      }
    });
  });

  // 3. Merge preserving existing sort order + ES-owned Column G
  const finalRows = [];
  const seenKeys = {};
  let addedCount = 0;

  // Keep existing keys in their current sort order
  existingOrder.forEach((key) => {
    const ex = existingMap[key];
    if (teacherRowsMap[key]) {
      const t6 = teacherRowsMap[key];
      finalRows.push([t6[0], t6[1], t6[2], t6[3], t6[4], t6[5], ex.esChecked]);
      seenKeys[key] = true;
    } else if (ex.esChecked) {
      // Retain row if ES already ticked Col G = true so follow-up records are never lost
      finalRows.push(ex.row);
      seenKeys[key] = true;
    }
    // Else: deleted from teacher tab AND Col G is false -> omit
  });

  // Append newly added students at the bottom with Col G = false
  teacherRowsOrder.forEach((key) => {
    if (seenKeys[key]) return;
    const t6 = teacherRowsMap[key];
    finalRows.push([t6[0], t6[1], t6[2], t6[3], t6[4], t6[5], false]);
    seenKeys[key] = true;
    addedCount++;
  });

  // 4. Remove existing filter before resizing/writing so new rows are cleanly included
  const existingFilter = masterSheet.getFilter();
  if (existingFilter) existingFilter.remove();

  const prevLastRow = masterSheet.getLastRow();
  if (prevLastRow >= 3) {
    masterSheet.getRange(3, 1, prevLastRow - 2, 7).clearContent().clearDataValidations();
  }

  if (finalRows.length > 0) {
    if (masterSheet.getMaxRows() < finalRows.length + 2) {
      masterSheet.insertRowsAfter(masterSheet.getMaxRows(), (finalRows.length + 2) - masterSheet.getMaxRows());
    }
    const writeRange = masterSheet.getRange(3, 1, finalRows.length, 7);
    writeRange.setValues(finalRows);
    masterSheet.getRange(3, 4, finalRows.length, 3).setWrap(true);
    masterSheet.getRange(3, 5, finalRows.length, 1).insertCheckboxes().setHorizontalAlignment('center');
    masterSheet.getRange(3, 7, finalRows.length, 1).insertCheckboxes().setHorizontalAlignment('center').setBackground('#EFF6FF');
  }

  // Attach native Google Sheets Filter on A2:G (Rows 1-2 stay frozen)
  const filterRowCount = Math.max(2, finalRows.length + 1);
  masterSheet.getRange(2, 1, filterRowCount, 7).createFilter();
  masterSheet.setFrozenRows(2);

  // Update Row 1 banner with ES instructions + Last Synced timestamp
  const bannerText = '⚠️ MASTER SUMMARY — Teachers: do NOT edit this tab (use your own name tab to enter recommendations & tick "' + headers[4] + '"). ES Team: tick "' + headers[6] + '" (Col G) directly here and use Row 2 filter arrows to sort/filter freely. | Last Synced: ' + syncedAt + ' HKT';
  const bannerRange = masterSheet.getRange(1, 1, 1, 7);
  bannerRange.merge()
    .setValue(bannerText)
    .setBackground('#FFF8E1')
    .setFontColor('#78350F')
    .setFontWeight('bold')
    .setFontSize(10)
    .setWrap(true)
    .setVerticalAlignment('middle');
  masterSheet.setRowHeight(1, 40);
  masterSheet.getRange('A1').setNote('Last Synced: ' + syncedAt + ' HKT (' + finalRows.length + ' rows)');

  // 5. Upgrade Completion Tracker Column E formulas to COUNTIFS from Master Summary
  if (trackerSheet) {
    const tLastRow = trackerSheet.getLastRow();
    if (tLastRow >= 2) {
      const colAVals = trackerSheet.getRange(2, 1, tLastRow - 1, 1).getDisplayValues();
      colAVals.forEach((r, idx) => {
        const name = String(r[0] || '').trim();
        if (!name || name.toUpperCase() === 'TOTAL') return;
        const rowNum = idx + 2;
        const targetFormula = "=COUNTIFS('Master Summary'!$A$3:$A, A" + rowNum + ", 'Master Summary'!$G$3:$G, TRUE)";
        const curFormula = String(trackerSheet.getRange(rowNum, 5).getFormula() || '');
        if (curFormula !== targetFormula) {
          trackerSheet.getRange(rowNum, 5).setFormula(targetFormula);
        }
      });
    }
  }

  // If migrating an old =QUERY sheet, also update Master Summary protection so ES Team can edit Col G + sort/filter
  if (isLegacyQuery) {
    const isTest = typeof getTestMode_ === 'function' ? getTestMode_() : false;
    const esEmails = isTest ? [] : getStaffDirectoryStore_()
      .filter((s) => s.group === 'ES Team' && s.email && String(s.email).indexOf('@') > -1)
      .map((s) => String(s.email).trim().toLowerCase());
    rlApplyMasterAndTrackerProtections_(masterSheet, trackerSheet, esEmails);
  }

  return {
    ok: true,
    fileId: id,
    migratedLegacyQuery: isLegacyQuery,
    rowCount: finalRows.length,
    addedCount: addedCount,
    syncedAt: syncedAt,
    message: 'Synced Master Summary (' + finalRows.length + ' row(s)' + (addedCount > 0 ? (', +' + addedCount + ' new') : '') + (isLegacyQuery ? ', migrated from =QUERY' : '') + ') at ' + syncedAt + ' HKT.'
  };
}

/**
 * UI endpoint: syncs a single Recommendation List by Directory ID immediately.
 */
function syncRecommendationListMasterNow(listId) {
  const id = String(listId || '').trim();
  if (!id) throw new Error('Missing Recommendation List ID.');
  const dir = rlGetDirectoryStore_();
  const target = dir.find((d) => d.id === id);
  if (!target || !target.fileId) throw new Error('Recommendation List not found in directory.');

  const res = syncRecommendationListMaster(target.fileId);
  target.lastSyncedAt = res.syncedAt;
  target.lastSyncedRowCount = res.rowCount;
  rlSaveDirectoryStore_(dir);

  const isTest = typeof getTestMode_ === 'function' ? getTestMode_() : false;
  const visible = isTest ? dir : dir.filter((d) => !d.isTest);
  return {
    ok: true,
    rowCount: res.rowCount,
    addedCount: res.addedCount,
    syncedAt: res.syncedAt,
    migratedLegacyQuery: res.migratedLegacyQuery,
    directory: visible,
    message: res.message
  };
}

/**
 * Single shared time-driven trigger handler (every 10 min) — avoids Google's 20-trigger limit.
 * Loops through active (non-trashed) lists in RL_DIRECTORY with per-sheet try/catch isolation.
 */
function rlSyncAllActiveMasters() {
  const isTest = typeof getTestMode_ === 'function' ? getTestMode_() : false;
  const dir = rlGetDirectoryStore_();
  let updated = false;

  dir.forEach((rec) => {
    if (!rec || !rec.fileId) return;
    if (!isTest && rec.isTest) return;
    try {
      const f = DriveApp.getFileById(rec.fileId);
      if (f.isTrashed()) return;
      const res = syncRecommendationListMaster(rec.fileId);
      rec.lastSyncedAt = res.syncedAt;
      rec.lastSyncedRowCount = res.rowCount;
      updated = true;
    } catch (err) {
      Logger.log('rlSyncAllActiveMasters error on ' + rec.fileId + ': ' + (err && err.message ? err.message : err));
    }
  });

  if (updated) rlSaveDirectoryStore_(dir);
}

function getRecommendationAutoSyncStatus() {
  const triggers = ScriptApp.getProjectTriggers();
  const matching = triggers.filter((t) => t.getHandlerFunction() === RL_AUTO_SYNC_HANDLER);
  return {
    ok: true,
    enabled: matching.length > 0,
    triggerCount: matching.length,
    intervalMinutes: 10
  };
}

function toggleRecommendationAutoSync(enabled) {
  const wantOn = Boolean(enabled);
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach((t) => {
    if (t.getHandlerFunction() === RL_AUTO_SYNC_HANDLER) {
      ScriptApp.deleteTrigger(t);
    }
  });

  if (wantOn) {
    ScriptApp.newTrigger(RL_AUTO_SYNC_HANDLER)
      .timeBased()
      .everyMinutes(10)
      .create();
  }

  return {
    ok: true,
    enabled: wantOn,
    intervalMinutes: 10,
    message: wantOn
      ? 'Auto-Sync Master ENABLED (runs every 10 minutes across all active Recommendation Lists).'
      : 'Auto-Sync Master DISABLED.'
  };
}

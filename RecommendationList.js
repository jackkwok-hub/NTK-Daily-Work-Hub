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
  return {
    ok: true,
    isTest: isTest,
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

  // Tab 1: Master Summary (reuse default Sheet1)
  const masterSheet = ss.getSheets()[0];
  masterSheet.setName('Master Summary');
  masterSheet.getRange(1, 1, 1, headers.length).merge()
    .setValue('⚠️ READ-ONLY SUMMARY: Teachers, please do NOT edit this tab. Click your own name tab at the bottom (or use the direct link in your email) to enter student recommendations & tick "' + headers[4] + '" — it will sync here automatically.')
    .setBackground('#FFF8E1')
    .setFontColor('#78350F')
    .setFontWeight('bold')
    .setFontSize(10)
    .setWrap(true)
    .setVerticalAlignment('middle');
  masterSheet.setRowHeight(1, 38);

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
  const queryRanges = [];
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
      rowValues.push([
        teacherFormula,
        stu ? stu.studentId : '',
        stu ? stu.studentName : '',
        '',
        false,
        '',
        false
      ]);
    }

    if (totalDataRows > 0) {
      tSheet.getRange(2, 1, totalDataRows, headers.length).setValues(rowValues);
      // Insert real Google Sheets checkboxes on Super Intensive? (Col E) & ES Follow Up (Col G)
      tSheet.getRange(2, 5, totalDataRows, 1).insertCheckboxes().setHorizontalAlignment('center');
      tSheet.getRange(2, 7, totalDataRows, 1).insertCheckboxes().setHorizontalAlignment('center');
      // Soft tint on Teacher input columns (D:F) and ES Follow Up (G)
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
    queryRanges.push("'" + escapedTab + "'!A2:G");

    const rowNum = idx + 2;
    const recCountFormula = prefillEnabled
      ? "=ARRAYFORMULA(SUM(N((LEN('" + escapedTab + "'!D2:D)>0)+(LEN('" + escapedTab + "'!F2:F)>0)+('" + escapedTab + "'!E2:E=TRUE)>0)))"
      : "=COUNTA('" + escapedTab + "'!C2:C)";

    trackerRows.push([
      tName,
      '=HYPERLINK("' + gidUrl + '", "Open ' + tabName.replace(/"/g, '') + ' Tab")',
      recCountFormula,
      "=COUNTIF('" + escapedTab + "'!E2:E, TRUE)",
      "=COUNTIF('" + escapedTab + "'!G2:G, TRUE)",
      '=MAX(0, C' + rowNum + '-E' + rowNum + ')',
      '=IF(C' + rowNum + '>0, "Submitted ("&C' + rowNum + '&")", "Not Started")'
    ]);
  });

  // Wire Master Summary live QUERY formula at Row 3
  if (queryRanges.length > 0) {
    const whereClause = prefillEnabled
      ? 'WHERE Col4 IS NOT NULL OR Col5 = TRUE OR Col6 IS NOT NULL'
      : 'WHERE Col2 IS NOT NULL OR Col3 IS NOT NULL';
    const queryFormula = '=QUERY({' + queryRanges.join('; ') + '}, "SELECT * ' + whereClause + '", 0)';
    masterSheet.getRange('A3').setFormula(queryFormula);
  }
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

  // Protect Master Summary & Completion Tracker from teachers
  try {
    const owner = Session.getEffectiveUser();
    const protectReadOnly_ = (sh) => {
      const prot = sh.protect().setDescription('Read-only summary — teachers please fill in your own tab');
      prot.addEditor(owner);
      prot.removeEditors(prot.getEditors());
      if (prot.canDomainEdit()) prot.setDomainEdit(false);
    };
    protectReadOnly_(masterSheet);
    protectReadOnly_(trackerSheet);
  } catch (e) {}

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

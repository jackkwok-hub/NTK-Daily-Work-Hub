/**
 * NTK Daily Work Hub - Tab 6: Course Feedback Requests
 * Reads directly from KLN Student Base, filters by Season / Round / Date Range,
 * groups by Course + Teacher (or Teacher / Student + Course), and tracks sent status per Season + Round.
 */

const CF_SUMMARY_HEADERS = [
  'Student ID', 'Student Name', 'System', 'Subject', 'Level',
  'Course / Bill Name', 'Sessions', 'Date Range', 'School', 'Grade'
];

const CF_DEFAULT_CONFIG = {
  ccList: 'jack.kwok@ntk.edu.hk, cynthia.lau@ntk.edu.hk',
  feedbackLink: '',
  deadlineIso: '2026-12-23',
  includeTable: true,
  selectedColumns: CF_SUMMARY_HEADERS.slice(),
  subjectTemplate: '{Season} {Round} Course Feedback Request | {Course}',
  bodyTemplate: [
    'Dear {Teacher},',
    '',
    'Thank you for teaching {Course} during {Season} ({Round}).',
    '',
    'Could you please share brief feedback on the students\' class performance and progress by {Deadline}?',
    '',
    '{Link}',
    '',
    'Below is the student summary for your reference. Thank you!'
  ].join('\n')
};

function getCourseFeedbackSavedDates_() {
  const raw = PropertiesService.getUserProperties().getProperty('CF_SAVED_DATE_RANGES');
  if (!raw) return [];
  try {
    const parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? parsed : [];
  } catch (e) {
    return [];
  }
}

function saveCourseFeedbackDateRange(payload) {
  const startDate = String((payload && payload.startDate) || '').trim();
  const endDate = String((payload && payload.endDate) || '').trim();
  const monthTab = String((payload && payload.monthTab) || '').trim();
  const season = String((payload && payload.season) || '').trim();
  const round = String((payload && payload.round) || '').trim();
  if (!startDate && !endDate) {
    return { ok: true, savedDateRanges: getCourseFeedbackSavedDates_() };
  }

  const label = String((payload && payload.label) || '').trim() ||
    ((season ? (season + (round ? ' ' + round : '') + ': ') : '') + (startDate || 'Start') + ' → ' + (endDate || 'End'));

  const list = getCourseFeedbackSavedDates_();
  const key = [monthTab, startDate, endDate].join('|');
  const existingIdx = list.findIndex((item) => [item.monthTab || '', item.startDate || '', item.endDate || ''].join('|') === key);

  const entry = {
    id: existingIdx > -1 ? list[existingIdx].id : ('dr_' + new Date().getTime() + '_' + Math.floor(Math.random() * 1000)),
    label: label,
    monthTab: monthTab,
    startDate: startDate,
    endDate: endDate,
    season: season,
    round: round
  };

  if (existingIdx > -1) list.splice(existingIdx, 1);
  list.unshift(entry);
  const trimmed = list.slice(0, 15);
  PropertiesService.getUserProperties().setProperty('CF_SAVED_DATE_RANGES', JSON.stringify(trimmed));
  return { ok: true, savedDateRanges: trimmed, message: 'Memorized date range: ' + label };
}

function deleteCourseFeedbackDateRange(id) {
  const targetId = String(id || '').trim();
  const list = getCourseFeedbackSavedDates_().filter((item) => item.id !== targetId);
  PropertiesService.getUserProperties().setProperty('CF_SAVED_DATE_RANGES', JSON.stringify(list));
  return { ok: true, savedDateRanges: list, message: 'Deleted saved date range.' };
}

function getCourseFeedbackConfig() {
  const props = PropertiesService.getUserProperties();
  let cfg = Object.assign({}, CF_DEFAULT_CONFIG);
  const raw = props.getProperty('CF_CONFIG');
  if (raw) {
    try { cfg = Object.assign(cfg, JSON.parse(raw)); } catch (e) {}
  }

  let sentLog = {};
  const rawLog = props.getProperty('CF_SENT_LOG');
  if (rawLog) {
    try { sentLog = JSON.parse(rawLog); } catch (e) {}
  }

  let generatedSheets = {};
  const rawGen = props.getProperty('CF_GENERATED_SHEETS');
  if (rawGen) {
    try { generatedSheets = JSON.parse(rawGen); } catch (e) {}
  }

  return {
    ok: true,
    config: cfg,
    sentLog: sentLog,
    generatedSheets: generatedSheets,
    savedDateRanges: getCourseFeedbackSavedDates_(),
    studentBaseUrl: props.getProperty('STUDENT_BASE_URL') || ''
  };
}

function saveCourseFeedbackConfig(payload) {
  const props = PropertiesService.getUserProperties();
  const selCols = Array.isArray(payload.selectedColumns) && payload.selectedColumns.length > 0
    ? payload.selectedColumns.map(String)
    : CF_SUMMARY_HEADERS.slice();
  const nextCfg = {
    ccList: String(payload.ccList || '').trim(),
    feedbackLink: String(payload.feedbackLink || '').trim(),
    deadlineIso: String(payload.deadlineIso || CF_DEFAULT_CONFIG.deadlineIso).trim(),
    includeTable: payload.includeTable !== false,
    selectedColumns: selCols,
    subjectTemplate: String(payload.subjectTemplate || CF_DEFAULT_CONFIG.subjectTemplate).trim(),
    bodyTemplate: String(payload.bodyTemplate || CF_DEFAULT_CONFIG.bodyTemplate)
  };
  props.setProperty('CF_CONFIG', JSON.stringify(nextCfg));
  return { ok: true, config: nextCfg, message: 'Course Feedback template & settings saved.' };
}

function resetCourseFeedbackSent(seasonRoundKey) {
  const key = String(seasonRoundKey || '').trim();
  if (!key) throw new Error('Missing Season/Round key.');
  const props = PropertiesService.getUserProperties();
  let sentLog = {};
  const rawLog = props.getProperty('CF_SENT_LOG');
  if (rawLog) {
    try { sentLog = JSON.parse(rawLog); } catch (e) {}
  }
  delete sentLog[key];
  props.setProperty('CF_SENT_LOG', JSON.stringify(sentLog));
  return { ok: true, sentLog: sentLog, message: 'Reset sent statuses for ' + key + '.' };
}

/**
 * Scans KLN Student Base for a YYYY-MM tab + Date Range and builds feedback request groups.
 */
function scanCourseFeedbackGroups(payload) {
  const props = PropertiesService.getUserProperties();
  const sheetUrlOrId = payload.sheetUrlOrId || props.getProperty('STUDENT_BASE_ID');
  if (!sheetUrlOrId) throw new Error('Please connect KLN Student Base in Tab 2 first.');

  const monthTab = String(payload.monthTab || '').trim();
  const startDate = String(payload.startDate || '').trim();
  const endDate = String(payload.endDate || '').trim();
  const lessonTypeFilter = String(payload.lessonTypeFilter || 'INTENSIVE_CO').trim().toUpperCase();
  const groupingType = String(payload.groupingType || 'course_teacher').trim().toLowerCase();
  const courseSearch = String(payload.courseSearch || '').trim().toLowerCase();

  if (!monthTab) throw new Error('Please select a Student Base YYYY-MM tab.');

  const sheetId = extractStudentBaseId_(sheetUrlOrId);
  const ss = SpreadsheetApp.openById(sheetId);
  const sheet = ss.getSheetByName(monthTab);
  if (!sheet) throw new Error('Tab "' + monthTab + '" not found in Student Base.');

  const rawData = sheet.getDataRange().getDisplayValues();
  if (rawData.length < 2) return { ok: true, groups: [], totalRowsMatched: 0, unmatchedTeachers: [] };

  const tz = Session.getScriptTimeZone() || 'Asia/Hong_Kong';
  const rawHeaders = rawData[0].map((h) => String(h || '').trim().toLowerCase());

  const targetHeaders = [
    'Student ID', 'Student Name', 'Date', 'System', 'Subject',
    'Level', 'Type', 'Bill Name', 'Session', 'Start Time',
    'End Time', 'Teacher', 'School', 'Student Grade'
  ];
  const colIdx = {};
  targetHeaders.forEach((h) => {
    colIdx[h] = rawHeaders.indexOf(h.toLowerCase());
  });

  if (colIdx['Student Name'] === -1 || colIdx['Date'] === -1) {
    throw new Error('Missing required columns ("Student Name" or "Date") in tab "' + monthTab + '".');
  }

  const teachersList = getTeachersStore_();
  const unmatchedSet = {};
  const groupsMap = {};
  let totalRowsMatched = 0;

  for (let i = 1; i < rawData.length; i++) {
    const r = rawData[i];
    const dateStr = formatRdDate_(r[colIdx['Date']], tz);
    if (!dateStr) continue;
    if (startDate && dateStr < startDate) continue;
    if (endDate && dateStr > endDate) continue;

    const sId = colIdx['Student ID'] > -1 ? String(r[colIdx['Student ID']] || '').trim() : '';
    const sName = String(r[colIdx['Student Name']] || '').trim();
    if (!sName) continue;

    const bName = colIdx['Bill Name'] > -1 ? String(r[colIdx['Bill Name']] || '').trim() : '';
    const typeStr = colIdx['Type'] > -1 ? String(r[colIdx['Type']] || '').trim() : '';
    const tName = colIdx['Teacher'] > -1 ? String(r[colIdx['Teacher']] || '').trim() : '';

    // Filter by lesson type
    const isCoPlw = /co[\s-]*pl/i.test(typeStr);
    const isCo = typeStr.toUpperCase().includes('CO');
    if (lessonTypeFilter === 'INTENSIVE_CO' && !isCo) continue;
    if (lessonTypeFilter === 'CO_PLW' && !isCoPlw) continue;

    if (courseSearch) {
      const hay = (bName + ' ' + sName + ' ' + tName).toLowerCase();
      if (!hay.includes(courseSearch)) continue;
    }

    let key = '';
    if (groupingType === 'teacher') {
      key = tName || '(Unassigned Teacher)';
    } else if (groupingType === 'student_course') {
      key = sId + '|||' + sName + '|||' + bName;
    } else {
      key = (bName || '(No Course Name)') + '|||' + (tName || '(Unassigned)');
    }

    if (!groupsMap[key]) {
      groupsMap[key] = {
        key: key,
        courseName: bName || '(No Course Name)',
        primaryTeacher: tName || 'Teacher',
        rows: [],
        teachersSet: {},
        emailsSet: {},
        studentsSet: {},
        coursesSet: {}
      };
    }

    const cleanRow = targetHeaders.map((h) => {
      const idx = colIdx[h];
      if (idx === -1 || r[idx] === undefined) return '';
      if (h === 'Date') return dateStr;
      if (h === 'Start Time' || h === 'End Time') return formatRdTime_(r[idx]);
      return String(r[idx] === null ? '' : r[idx]).trim();
    });

    groupsMap[key].rows.push(cleanRow);
    groupsMap[key].studentsSet[sId ? (sId + ' - ' + sName) : sName] = true;
    if (bName) groupsMap[key].coursesSet[bName] = true;
    totalRowsMatched++;

    if (tName) {
      groupsMap[key].teachersSet[tName] = true;
      const email = resolveTeacherEmail_(tName, teachersList);
      if (email) {
        groupsMap[key].emailsSet[email] = true;
      } else {
        unmatchedSet[tName] = true;
      }
    }
  }

  const groups = [];
  Object.keys(groupsMap).forEach((k) => {
    const g = groupsMap[k];
    const teachers = Object.keys(g.teachersSet).sort();
    const emails = Object.keys(g.emailsSet).sort();
    const students = Object.keys(g.studentsSet).sort();
    const courses = Object.keys(g.coursesSet).sort();

    g.rows.sort((a, b) => (a[2] + ' ' + a[9]).localeCompare(b[2] + ' ' + b[9]));

    // Summarize raw session rows into unique students per course
    const stuMap = {};
    g.rows.forEach((row) => {
      const sId = String(row[0] || '').trim();
      const sName = String(row[1] || '').trim();
      const dt = String(row[2] || '').trim();
      const sys = String(row[3] || '').trim();
      const subj = String(row[4] || '').trim();
      const lvl = String(row[5] || '').trim();
      const bName = String(row[7] || '').trim();
      const school = String(row[12] || '').trim();
      const grade = String(row[13] || '').trim();
      const sKey = (sId || sName).toLowerCase() + '|||' + bName.toLowerCase();
      if (!stuMap[sKey]) {
        stuMap[sKey] = {
          sId: sId, sName: sName, sys: sys, subj: subj, lvl: lvl,
          bName: bName, school: school, grade: grade,
          sessions: 0, minDate: dt, maxDate: dt
        };
      }
      stuMap[sKey].sessions += 1;
      if (dt && (!stuMap[sKey].minDate || dt < stuMap[sKey].minDate)) stuMap[sKey].minDate = dt;
      if (dt && (!stuMap[sKey].maxDate || dt > stuMap[sKey].maxDate)) stuMap[sKey].maxDate = dt;
    });

    const summaryRows = Object.keys(stuMap).map((sk) => {
      const s = stuMap[sk];
      const dateRange = (s.minDate && s.maxDate && s.minDate !== s.maxDate)
        ? (s.minDate + ' ~ ' + s.maxDate)
        : (s.minDate || '');
      return [s.sId, s.sName, s.sys, s.subj, s.lvl, s.bName, String(s.sessions), dateRange, s.school, s.grade];
    }).sort((a, b) => a[1].localeCompare(b[1]) || a[5].localeCompare(b[5]));

    const firstNames = teachers.map((t) => String(t || '').trim().split(/\s+/)[0]).filter(Boolean);
    const firstNameGreeting = firstNames.length > 0 ? firstNames.join(' & ') : 'Teacher';

    groups.push({
      key: g.key,
      courseName: groupingType === 'teacher' ? (courses.length > 1 ? courses.length + ' Courses' : (courses[0] || 'Courses')) : g.courseName,
      courses: courses,
      teacherDisplay: teachers.join(', ') || 'Teacher',
      teacherFirstName: firstNameGreeting,
      teachers: teachers,
      emails: emails,
      students: students,
      uniqueStudentCount: summaryRows.length,
      rowCount: g.rows.length,
      headers: targetHeaders,
      rows: g.rows,
      summaryHeaders: CF_SUMMARY_HEADERS,
      summaryRows: summaryRows
    });
  });

  groups.sort((a, b) => a.teacherDisplay.localeCompare(b.teacherDisplay) || a.courseName.localeCompare(b.courseName));

  return {
    ok: true,
    monthTab: monthTab,
    totalRowsMatched: totalRowsMatched,
    groups: groups,
    unmatchedTeachers: Object.keys(unmatchedSet).sort()
  };
}

function sanitizeSheetTabName_(name) {
  let clean = String(name || 'Teacher').replace(/[\[\]\*\?\/\\:]/g, ' ').replace(/\s+/g, ' ').trim();
  if (!clean) clean = 'Teacher';
  return clean.substring(0, 80);
}

/**
 * Generates a shared multi-tab Google Sheet for Course Feedback:
 *   - Tab 1: Master Summary (live QUERY stacking all teacher tabs)
 *   - Tab 2: Completion Tracker (live formulas per teacher + % completion)
 *   - Tabs 3..N: 1 dedicated tab per teacher with direct #gid=... links
 * Respects Global Test Mode via shareHubSpreadsheet_().
 */
function generateSharedFeedbackSheet(payload) {
  const seasonRoundKey = String(payload.seasonRoundKey || 'Course Feedback').trim();
  const monthTab = String(payload.monthTab || '').trim();
  const groups = Array.isArray(payload.groups) ? payload.groups : [];
  if (groups.length === 0) {
    throw new Error('No feedback batches available. Please scan courses first.');
  }

  // Group unique student/course rows by Teacher
  const teacherMap = {};
  const allEmailsSet = {};

  groups.forEach((g) => {
    const tList = Array.isArray(g.teachers) && g.teachers.length > 0 ? g.teachers : [g.teacherDisplay || 'Unassigned'];
    const sRows = Array.isArray(g.summaryRows) && g.summaryRows.length > 0 ? g.summaryRows : [];
    const tEmails = Array.isArray(g.emails) ? g.emails : [];

    tList.forEach((tName, tIdx) => {
      const cleanTeacher = String(tName || 'Unassigned').trim();
      if (!teacherMap[cleanTeacher]) {
        teacherMap[cleanTeacher] = {
          teacherName: cleanTeacher,
          email: tEmails[tIdx] || resolveStaffEmail_(cleanTeacher) || '',
          seenKeys: {},
          rows: []
        };
      }
      if (teacherMap[cleanTeacher].email) {
        allEmailsSet[teacherMap[cleanTeacher].email.toLowerCase()] = true;
      }

      sRows.forEach((sr) => {
        // sr: [sId, sName, sys, subj, lvl, bName, sessions, dateRange, school, grade]
        const dedupKey = (sr[0] || sr[1] || '').toLowerCase() + '|' + (sr[5] || '').toLowerCase();
        if (teacherMap[cleanTeacher].seenKeys[dedupKey]) return;
        teacherMap[cleanTeacher].seenKeys[dedupKey] = true;
        teacherMap[cleanTeacher].rows.push([
          cleanTeacher,
          sr[5] || '',
          sr[0] || '',
          sr[1] || '',
          sr[2] || '',
          sr[3] || '',
          sr[4] || '',
          Number(sr[6]) || 1,
          sr[7] || '',
          '',
          ''
        ]);
      });
    });
  });

  const teacherNames = Object.keys(teacherMap).sort();
  if (teacherNames.length === 0) {
    throw new Error('No teachers found in the scanned batches.');
  }

  const tz = Session.getScriptTimeZone() || 'Asia/Hong_Kong';
  const stamp = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm');
  const title = 'Course Feedback — ' + seasonRoundKey + (monthTab ? (' (' + monthTab + ')') : '');
  const ss = SpreadsheetApp.create(title);
  const ssUrl = ss.getUrl();

  const feedbackHeaders = [
    'Teacher', 'Course / Bill Name', 'Student ID', 'Student Name',
    'System', 'Subject', 'Level', 'Sessions', 'Date Range',
    'Class Performance & Progress Feedback', 'Recommended Next Steps / Remarks'
  ];

  // Tab 1: Master Summary (reuse default Sheet1)
  const masterSheet = ss.getSheets()[0];
  masterSheet.setName('Master Summary');
  // Row 1: Merged instruction banner
  const bannerRange = masterSheet.getRange(1, 1, 1, feedbackHeaders.length);
  bannerRange.merge()
    .setValue('⚠️ READ-ONLY SUMMARY: Teachers, please do NOT edit this tab. Click your own name tab at the bottom (or use the direct link in your email) to enter your feedback — it will sync here automatically.')
    .setBackground('#FFF8E1')
    .setFontColor('#78350F')
    .setFontWeight('bold')
    .setFontSize(10)
    .setWrap(true)
    .setVerticalAlignment('middle');
  masterSheet.setRowHeight(1, 38);

  // Row 2: Red table header bar
  masterSheet.getRange(2, 1, 1, feedbackHeaders.length)
    .setValues([feedbackHeaders])
    .setFontWeight('bold')
    .setBackground('#A60B2B')
    .setFontColor('#FFFFFF');
  masterSheet.setFrozenRows(2);

  // Tab 2: Completion Tracker
  const trackerSheet = ss.insertSheet('Completion Tracker');
  const trackerHeaders = ['Teacher', 'Direct Tab Link', 'Total Students', 'Feedback Filled', 'Pending', 'Completion %', 'Status'];
  trackerSheet.getRange(1, 1, 1, trackerHeaders.length)
    .setValues([trackerHeaders])
    .setFontWeight('bold')
    .setBackground('#18181B')
    .setFontColor('#FFFFFF');
  trackerSheet.setFrozenRows(1);

  // Tabs 3..N: 1 dedicated tab per teacher
  const teacherLinks = {};
  const queryRanges = [];
  const trackerRows = [];
  const usedTabNames = { 'Master Summary': true, 'Completion Tracker': true };

  teacherNames.forEach((tName, idx) => {
    const info = teacherMap[tName];
    let tabName = sanitizeSheetTabName_(tName);
    let suffix = 2;
    while (usedTabNames[tabName]) {
      tabName = sanitizeSheetTabName_(tName + ' ' + suffix);
      suffix++;
    }
    usedTabNames[tabName] = true;

    const tSheet = ss.insertSheet(tabName);
    tSheet.getRange(1, 1, 1, feedbackHeaders.length)
      .setValues([feedbackHeaders])
      .setFontWeight('bold')
      .setBackground('#A60B2B')
      .setFontColor('#FFFFFF');
    tSheet.setFrozenRows(1);

    info.rows.sort((a, b) => String(a[1]).localeCompare(String(b[1])) || String(a[3]).localeCompare(String(b[3])));
    if (info.rows.length > 0) {
      tSheet.getRange(2, 1, info.rows.length, feedbackHeaders.length).setValues(info.rows);
      // Highlight feedback input columns (Cols J & K) in soft cream
      tSheet.getRange(2, 10, info.rows.length, 2).setBackground('#FFFBEB').setWrap(true);
    }

    tSheet.autoResizeColumns(1, 9);
    tSheet.setColumnWidth(10, 340);
    tSheet.setColumnWidth(11, 240);

    const gidUrl = ssUrl + '#gid=' + tSheet.getSheetId();
    teacherLinks[tName] = gidUrl;
    if (info.email) teacherLinks[info.email.toLowerCase()] = gidUrl;

    const escapedTab = tabName.replace(/'/g, "''");
    queryRanges.push("'" + escapedTab + "'!A2:K");

    const rowNum = idx + 2;
    trackerRows.push([
      tName,
      '=HYPERLINK("' + gidUrl + '", "Open ' + tabName.replace(/"/g, '') + ' Tab")',
      "=COUNTA('" + escapedTab + "'!D2:D)",
      "=COUNTA('" + escapedTab + "'!J2:J)",
      '=C' + rowNum + '-D' + rowNum,
      '=IF(C' + rowNum + '=0, 0, D' + rowNum + '/C' + rowNum + ')',
      '=IF(C' + rowNum + '=0, "N/A", IF(D' + rowNum + '>=C' + rowNum + ', "Complete", IF(D' + rowNum + '>0, "In Progress", "Not Started")))'
    ]);
  });

  // Wire Master Summary live QUERY formula at Row 3 (below banner + header)
  if (queryRanges.length > 0) {
    const queryFormula = '=QUERY({' + queryRanges.join('; ') + '}, "SELECT * WHERE Col1 IS NOT NULL", 0)';
    masterSheet.getRange('A3').setFormula(queryFormula);
  }
  masterSheet.autoResizeColumns(1, 9);
  masterSheet.setColumnWidth(10, 340);
  masterSheet.setColumnWidth(11, 240);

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
      '=IF(C' + totalRowIdx + '=0, 0, D' + totalRowIdx + '/C' + totalRowIdx + ')',
      ''
    ]]).setFontWeight('bold').setBackground('#F3F4F6');

    trackerSheet.getRange(2, 6, trackerRows.length + 1, 1).setNumberFormat('0.0%');

    const statusRange = trackerSheet.getRange(2, 7, trackerRows.length, 1);
    const ruleDone = SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo('Complete').setBackground('#C6EFCE').setFontColor('#006100').setRanges([statusRange]).build();
    const ruleProg = SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo('In Progress').setBackground('#FEF3C7').setFontColor('#92400E').setRanges([statusRange]).build();
    const ruleNone = SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo('Not Started').setBackground('#FFC7CE').setFontColor('#9C0006').setRanges([statusRange]).build();
    trackerSheet.setConditionalFormatRules([ruleDone, ruleProg, ruleNone]);
  }
  trackerSheet.autoResizeColumns(1, trackerHeaders.length);

  // Share with all teachers who have a tab + all ES Team members from Staff Directory (guarded by Global Test Mode)
  const teacherEmails = Object.keys(allEmailsSet).sort();
  const esEmails = getStaffDirectoryStore_()
    .filter((s) => s.group === 'ES Team' && s.email && String(s.email).includes('@'))
    .map((s) => String(s.email).trim().toLowerCase())
    .sort();
  const combinedEmails = Array.from(new Set(teacherEmails.concat(esEmails)));

  const shareRes = shareHubSpreadsheet_(ss, combinedEmails);

  // Protect Master Summary & Completion Tracker so teachers cannot accidentally overwrite formulas
  try {
    const owner = Session.getEffectiveUser();
    const protectReadOnlySheet_ = (sh) => {
      const prot = sh.protect().setDescription('Read-only summary — teachers please fill in your own tab');
      prot.addEditor(owner);
      prot.removeEditors(prot.getEditors());
      if (prot.canDomainEdit()) prot.setDomainEdit(false);
    };
    protectReadOnlySheet_(masterSheet);
    protectReadOnlySheet_(trackerSheet);
  } catch (e) {}

  // Persist generated sheet + per-teacher #gid links
  const props = PropertiesService.getUserProperties();
  let generatedSheets = {};
  const rawGen = props.getProperty('CF_GENERATED_SHEETS');
  if (rawGen) {
    try { generatedSheets = JSON.parse(rawGen); } catch (e) {}
  }
  generatedSheets[seasonRoundKey] = {
    url: ssUrl,
    name: title,
    createdAt: stamp,
    teacherCount: teacherNames.length,
    teacherLinks: teacherLinks,
    sharedTeachers: teacherEmails,
    sharedEs: esEmails,
    isTest: shareRes.isTest
  };
  props.setProperty('CF_GENERATED_SHEETS', JSON.stringify(generatedSheets));

  // Also save Master URL as default feedbackLink in CF_CONFIG
  let cfg = Object.assign({}, CF_DEFAULT_CONFIG);
  const rawCfg = props.getProperty('CF_CONFIG');
  if (rawCfg) { try { cfg = Object.assign(cfg, JSON.parse(rawCfg)); } catch (e) {} }
  cfg.feedbackLink = ssUrl;
  props.setProperty('CF_CONFIG', JSON.stringify(cfg));

  const shareSummary = shareRes.isTest
    ? ('TEST MODE: Sharing blocked. Intended editors: ' + teacherEmails.length + ' teacher(s) + ' + esEmails.length + ' ES.')
    : ('Shared as Editor with ' + teacherEmails.length + ' teacher(s) + ' + esEmails.length + ' ES (' + shareRes.shared.length + ' total).');

  return {
    ok: true,
    isTest: shareRes.isTest,
    url: ssUrl,
    name: title,
    teacherCount: teacherNames.length,
    teacherLinks: teacherLinks,
    generatedSheets: generatedSheets,
    sharedTeachers: teacherEmails,
    sharedEs: esEmails,
    intendedEditors: shareRes.intendedEditors,
    sharedEditors: shareRes.shared,
    message: 'Created "' + title + '" (' + teacherNames.length + ' teacher tabs + protected Master Summary & Completion Tracker). ' + shareSummary
  };
}

/**
 * Sends selected Course Feedback Request emails and records sent status per Season + Round.
 */
function sendCourseFeedbackEmails(payload) {
  const items = Array.isArray(payload.items) ? payload.items : [];
  if (items.length === 0) throw new Error('No feedback groups selected.');

  const seasonRoundKey = String(payload.seasonRoundKey || 'Default').trim();
  const ccList = String(payload.ccList || '').trim();
  const defaultFeedbackLink = String(payload.feedbackLink || '').trim();
  const tz = Session.getScriptTimeZone() || 'Asia/Hong_Kong';
  const timestamp = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm');

  const props = PropertiesService.getUserProperties();
  let sentLog = {};
  const rawLog = props.getProperty('CF_SENT_LOG');
  if (rawLog) {
    try { sentLog = JSON.parse(rawLog); } catch (e) {}
  }
  if (!sentLog[seasonRoundKey]) sentLog[seasonRoundKey] = {};

  const isTestMode = getTestMode_();
  let sentCount = 0;
  let skippedCount = 0;
  const results = [];

  items.forEach((item) => {
    const toField = (item.emails || []).filter(Boolean).join(',');
    if (!toField) {
      skippedCount++;
      results.push({ key: item.key, ok: false, status: 'Skipped: No matched email', isTest: isTestMode });
      return;
    }

    const includeTable = payload.includeTable !== false;
    const selectedCols = Array.isArray(payload.selectedColumns) && payload.selectedColumns.length > 0
      ? payload.selectedColumns
      : null;

    let tableHtml = '';
    if (includeTable) {
      const rawHeaders = (Array.isArray(item.summaryHeaders) && item.summaryHeaders.length > 0) ? item.summaryHeaders : (item.headers || []);
      const rawRows = (Array.isArray(item.summaryRows) && item.summaryRows.length > 0) ? item.summaryRows : (item.rows || []);
      let useHeaders = rawHeaders;
      let useRows = rawRows;
      if (selectedCols && rawHeaders.length > 0) {
        const keepIdx = [];
        rawHeaders.forEach((h, i) => {
          if (selectedCols.indexOf(h) > -1) keepIdx.push(i);
        });
        if (keepIdx.length > 0) {
          useHeaders = keepIdx.map((i) => rawHeaders[i]);
          useRows = rawRows.map((r) => keepIdx.map((i) => r[i]));
        }
      }
      tableHtml = buildRdHtmlTable_(useHeaders, useRows);
    }

    const effectiveLink = String(item.feedbackLink || defaultFeedbackLink || '').trim();
    const linkHtml = effectiveLink
      ? '<a href="' + effectiveLink + '" style="color:#A60B2B; font-weight:bold;">Open Your Course Feedback Tab</a>'
      : '';

    let bodyHtml = escapeHtmlServer_(item.body || '')
      .replace(/\{Link\}/g, linkHtml)
      .replace(/\n{3,}/g, '\n\n')
      .replace(/\n/g, '<br>');

    const mailOptions = {
      to: toField,
      subject: String(item.subject || '').trim(),
      htmlBody: `
        <div style="font-family:Arial,sans-serif;color:#1f2937;line-height:1.6;font-size:13.5px;">
          <p>${bodyHtml}</p>
          ${tableHtml}
          <br>
          <p style="font-size:11px;color:#6b7280;">${escapeHtmlServer_(seasonRoundKey)} | Generated: ${timestamp}</p>
        </div>`
    };
    if (ccList) mailOptions.cc = ccList;

    try {
      const sendRes = sendHubEmail_(mailOptions);
      const statusText = sendRes.isTest ? ('Test Sent: ' + timestamp) : ('Sent: ' + timestamp);
      if (!sendRes.isTest) {
        sentLog[seasonRoundKey][item.key] = statusText;
      }
      sentCount++;
      results.push({ key: item.key, ok: true, status: statusText, isTest: sendRes.isTest });
    } catch (err) {
      skippedCount++;
      results.push({ key: item.key, ok: false, status: 'Error: ' + (err.message || 'Send failed'), isTest: isTestMode });
    }
  });

  if (!isTestMode) {
    props.setProperty('CF_SENT_LOG', JSON.stringify(sentLog));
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
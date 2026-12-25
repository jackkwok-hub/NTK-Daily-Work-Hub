/**
 * NTK Daily Work Hub - Tab 6: Course Feedback Requests
 * Reads directly from KLN Student Base, filters by Season / Round / Date Range,
 * groups by Course + Teacher (or Teacher / Student + Course), and tracks sent status per Season + Round.
 */

const CF_DEFAULT_CONFIG = {
  ccList: 'jack.kwok@ntk.edu.hk, cynthia.lau@ntk.edu.hk',
  feedbackLink: '',
  deadlineIso: '2026-12-23',
  subjectTemplate: '{Season} {Round} Course Feedback Request | {Course}',
  bodyTemplate: [
    'Hi {Teacher},',
    '',
    'Thank you for teaching {Course} during {Season} ({Round}).',
    '',
    'Could you please share brief feedback on the students\' class performance and progress by {Deadline}?',
    '',
    '{Link}',
    '',
    'Below is the lesson & student summary for your reference. Thank you!'
  ].join('\n')
};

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

  return {
    ok: true,
    config: cfg,
    sentLog: sentLog,
    studentBaseUrl: props.getProperty('STUDENT_BASE_URL') || ''
  };
}

function saveCourseFeedbackConfig(payload) {
  const props = PropertiesService.getUserProperties();
  const nextCfg = {
    ccList: String(payload.ccList || '').trim(),
    feedbackLink: String(payload.feedbackLink || '').trim(),
    deadlineIso: String(payload.deadlineIso || CF_DEFAULT_CONFIG.deadlineIso).trim(),
    subjectTemplate: String(payload.subjectTemplate || CF_DEFAULT_CONFIG.subjectTemplate).trim(),
    bodyTemplate: String(payload.bodyTemplate || CF_DEFAULT_CONFIG.bodyTemplate)
  };
  props.setProperty('CF_CONFIG', JSON.stringify(nextCfg));
  return { ok: true, message: 'Course Feedback template & settings saved.' };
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

    groups.push({
      key: g.key,
      courseName: groupingType === 'teacher' ? (courses.length > 1 ? courses.length + ' Courses' : (courses[0] || 'Courses')) : g.courseName,
      courses: courses,
      teacherDisplay: teachers.join(', ') || 'Teacher',
      teachers: teachers,
      emails: emails,
      students: students,
      rowCount: g.rows.length,
      headers: targetHeaders,
      rows: g.rows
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

/**
 * Sends selected Course Feedback Request emails and records sent status per Season + Round.
 */
function sendCourseFeedbackEmails(payload) {
  const items = Array.isArray(payload.items) ? payload.items : [];
  if (items.length === 0) throw new Error('No feedback groups selected.');

  const seasonRoundKey = String(payload.seasonRoundKey || 'Default').trim();
  const ccList = String(payload.ccList || '').trim();
  const feedbackLink = String(payload.feedbackLink || '').trim();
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

    const tableHtml = buildRdHtmlTable_(item.headers || [], item.rows || []);
    const linkHtml = feedbackLink
      ? '<a href="' + feedbackLink + '" style="color:#A60B2B; font-weight:bold;">Open Course Feedback Form / Sheet</a>'
      : '';

    let bodyHtml = String(item.body || '')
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
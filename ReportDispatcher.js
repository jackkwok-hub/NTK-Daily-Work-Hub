/**
 * NTK Daily Work Hub - Tab 5: Report Dispatcher
 * Reads directly from KLN Student Base, filters by Date Range & Scenario:
 *   1. CO-PLW (Course to PLW)
 *   2. Multi-Teacher Transition (2+ teachers on the same course)
 *   3. Both (CO-PLW + Multi-Teacher)
 *   4. All Lessons
 * Detects Original Teacher via course code (KL-2627-...) in Lesson Remarks.
 */

const RD_ALL_COLUMNS = [
  'Student ID', 'Student Name', 'Date', 'System', 'Subject',
  'Level', 'Type', 'Bill Name', 'Session', 'Start Time',
  'End Time', 'Teacher', 'School', 'Student Grade', 'Handled By',
  'Course Code', 'Original Teacher'
];

const RD_DEFAULT_CONFIG = {
  ccList: 'jack.kwok@ntk.edu.hk, cynthia.lau@ntk.edu.hk, kyle.long@ntk.edu.hk, ofee.luo@ntk.edu.hk',
  includeTable: true,
  selectedColumns: RD_ALL_COLUMNS.slice(),
  templates: {
    co_plw: {
      subject: 'Course to PL arrangement for',
      body: [
        'Dear all,',
        '',
        'Please note that the following lessons are changed from CO to PLW, you can use the course materials accordingly.',
        '',
        'If you have any questions regarding this, you can check with the ES or Jack.',
        '',
        'Thank you !'
      ].join('\n')
    },
    multi_teacher: {
      subject: 'Winter course arrangement for',
      body: [
        'Dear all,',
        '',
        'Please note that the upcoming schedule involves multiple teachers. To ensure a seamless transition between classes, please coordinate with one another regarding lesson progress.',
        '',
        'If you have any questions regarding this, you can check with the ES or Jack.',
        '',
        'Thank you !'
      ].join('\n')
    },
    both: {
      subject: 'Course to PL & Multi-Teacher arrangement for',
      body: [
        'Dear all,',
        '',
        'Please note that the following lessons are changed from CO to PLW (you can use the course materials accordingly), and the upcoming schedule involves multiple teachers. To ensure a seamless transition between classes, please coordinate with one another regarding lesson progress.',
        '',
        'If you have any questions regarding this, you can check with the ES or Jack.',
        '',
        'Thank you !'
      ].join('\n')
    },
    all: {
      subject: 'Lesson schedule arrangement for',
      body: [
        'Dear all,',
        '',
        'Please find the upcoming lesson schedule below.',
        '',
        'If you have any questions regarding this, you can check with the ES or Jack.',
        '',
        'Thank you !'
      ].join('\n')
    }
  }
};

function getReportDispatcherConfig() {
  const props = PropertiesService.getUserProperties();
  let cfg = JSON.parse(JSON.stringify(RD_DEFAULT_CONFIG));
  const raw = props.getProperty('RD_DISPATCHER_CONFIG');
  if (raw) {
    try {
      const parsed = JSON.parse(raw);
      if (parsed.ccList !== undefined) cfg.ccList = parsed.ccList;
      if (parsed.includeTable !== undefined) cfg.includeTable = Boolean(parsed.includeTable);
      if (Array.isArray(parsed.selectedColumns) && parsed.selectedColumns.length > 0) {
        cfg.selectedColumns = parsed.selectedColumns;
      }
      if (parsed.templates) {
        Object.keys(cfg.templates).forEach((k) => {
          if (parsed.templates[k]) {
            cfg.templates[k] = Object.assign({}, cfg.templates[k], parsed.templates[k]);
          }
        });
      }
    } catch (e) {}
  }

  let sentLog = {};
  const rawSent = props.getProperty('RD_SENT_LOG');
  if (rawSent) {
    try { sentLog = JSON.parse(rawSent); } catch (e) {}
  }

  let materialsLog = {};
  const rawMat = props.getProperty('RD_MATERIALS_SENT_LOG');
  if (rawMat) {
    try { materialsLog = JSON.parse(rawMat); } catch (e) {}
  }

  return {
    ok: true,
    config: cfg,
    allColumns: RD_ALL_COLUMNS,
    sentLog: sentLog,
    materialsLog: materialsLog,
    studentBaseUrl: props.getProperty('STUDENT_BASE_URL') || '',
    studentBaseId: props.getProperty('STUDENT_BASE_ID') || ''
  };
}

function saveReportDispatcherConfig(payload) {
  const props = PropertiesService.getUserProperties();
  const nextCfg = {
    ccList: String(payload.ccList || '').trim(),
    includeTable: payload.includeTable !== undefined ? Boolean(payload.includeTable) : true,
    selectedColumns: Array.isArray(payload.selectedColumns) && payload.selectedColumns.length > 0
      ? payload.selectedColumns
      : RD_ALL_COLUMNS.slice(),
    templates: payload.templates || RD_DEFAULT_CONFIG.templates
  };
  props.setProperty('RD_DISPATCHER_CONFIG', JSON.stringify(nextCfg));
  return { ok: true, message: 'Report Dispatcher templates, table columns & CC saved.' };
}

function toggleRdMaterialsSent(groupKey, isSent) {
  const key = String(groupKey || '').trim();
  if (!key) throw new Error('Missing group key.');
  const props = PropertiesService.getUserProperties();
  let materialsLog = {};
  const raw = props.getProperty('RD_MATERIALS_SENT_LOG');
  if (raw) {
    try { materialsLog = JSON.parse(raw); } catch (e) {}
  }
  const tz = Session.getScriptTimeZone() || 'Asia/Hong_Kong';
  const timestamp = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm');
  if (isSent) {
    materialsLog[key] = 'Materials Sent: ' + timestamp;
  } else {
    delete materialsLog[key];
  }
  props.setProperty('RD_MATERIALS_SENT_LOG', JSON.stringify(materialsLog));
  return {
    ok: true,
    key: key,
    status: materialsLog[key] || '',
    materialsLog: materialsLog
  };
}

function parseRdSessionNum_(val) {
  const m = String(val || '').trim().match(/\d+/);
  return m ? parseInt(m[0], 10) : null;
}

function resolveTeacherEmail_(teacherFullName, teachersList) {
  return resolveStaffEmail_(teacherFullName, getStaffDirectoryStore_());
}

function formatRdDate_(val, tz) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, tz, 'yyyy-MM-dd');
  }
  const s = String(val || '').trim();
  const m = s.match(/^(\d{4}-\d{2}-\d{2})/);
  return m ? m[1] : s;
}

function formatRdTime_(val) {
  const s = String(val || '').trim();
  if (!s) return '';
  if (/\b(am|pm)\b/i.test(s)) return s;
  const m = s.match(/^(\d{1,2}):(\d{2})(?::\d{2})?$/);
  if (m) {
    let hr = parseInt(m[1], 10);
    const min = m[2];
    const ampm = hr >= 12 ? 'PM' : 'AM';
    hr = hr % 12;
    if (hr === 0) hr = 12;
    return (hr < 10 ? '0' + hr : '' + hr) + ':' + min + ' ' + ampm;
  }
  return s;
}

function extractCourseCode_(remarkText) {
  const m = String(remarkText || '').match(/(?:HK|KL)-\d{4}-[A-Z]{3}-\d{4}-\d{2}-[A-Z]/i);
  return m ? m[0].toUpperCase() : '';
}

/**
 * Scans KLN Student Base for a given YYYY-MM tab + optional Date Range,
 * maps each course code (KL-2627-...) to its Original Teacher across the full month,
 * groups lessons, and flags CO-PLW substitute teachers.
 */
function scanReportDispatcherGroups(payload) {
  const props = PropertiesService.getUserProperties();
  const sheetUrlOrId = payload.sheetUrlOrId || props.getProperty('STUDENT_BASE_ID');
  if (!sheetUrlOrId) throw new Error('Please connect KLN Student Base in Tab 2 first.');

  const monthTab = String(payload.monthTab || '').trim();
  const startDate = String(payload.startDate || '').trim();
  const endDate = String(payload.endDate || '').trim();
  const scenario = String(payload.scenario || 'co_plw').trim().toLowerCase();
  const groupingType = String(payload.groupingType || 'student_and_bill').trim().toLowerCase();
  const billSearch = String(payload.billSearch || '').trim().toLowerCase();
  const sessionMin = (payload.sessionMin !== '' && payload.sessionMin !== null && payload.sessionMin !== undefined) ? parseInt(payload.sessionMin, 10) : null;
  const sessionMax = (payload.sessionMax !== '' && payload.sessionMax !== null && payload.sessionMax !== undefined) ? parseInt(payload.sessionMax, 10) : null;
  const teacherCountMin = (payload.teacherCountMin !== '' && payload.teacherCountMin !== null && payload.teacherCountMin !== undefined) ? parseInt(payload.teacherCountMin, 10) : null;
  const teacherCountMax = (payload.teacherCountMax !== '' && payload.teacherCountMax !== null && payload.teacherCountMax !== undefined) ? parseInt(payload.teacherCountMax, 10) : null;

  if (!monthTab) throw new Error('Please select a YYYY-MM month tab.');

  const sheetId = extractStudentBaseId_(sheetUrlOrId);
  const ss = SpreadsheetApp.openById(sheetId);
  const sheet = ss.getSheetByName(monthTab);
  if (!sheet) throw new Error('Tab "' + monthTab + '" not found in Student Base.');

  const rawData = sheet.getDataRange().getDisplayValues();
  if (rawData.length < 2) return { ok: true, groups: [], totalRowsMatched: 0, unmatchedTeachers: [] };

  const tz = Session.getScriptTimeZone() || 'Asia/Hong_Kong';
  const rawHeaders = rawData[0].map((h) => String(h || '').trim().toLowerCase());

  const baseHeaders = [
    'Student ID', 'Student Name', 'Date', 'System', 'Subject',
    'Level', 'Type', 'Bill Name', 'Session', 'Start Time',
    'End Time', 'Teacher', 'School', 'Student Grade', 'Handled By'
  ];
  const colIdx = {};
  baseHeaders.forEach((h) => {
    colIdx[h] = rawHeaders.indexOf(h.toLowerCase());
  });
  const remarkColIdx = rawHeaders.indexOf('lesson remarks');

  if (colIdx['Student Name'] === -1 || colIdx['Date'] === -1) {
    throw new Error('Missing required columns ("Student Name" or "Date") in tab "' + monthTab + '".');
  }

  // Pass 1: Build Course Code -> Original Teacher map across the entire month tab
  // Prioritizes regular CO sessions over CO-PLW sessions when determining the original teacher.
  const mainCoCounts = {};
  const allCoCounts = {};

  if (remarkColIdx > -1 && colIdx['Teacher'] > -1) {
    for (let i = 1; i < rawData.length; i++) {
      const r = rawData[i];
      const code = extractCourseCode_(r[remarkColIdx]);
      const tName = String(r[colIdx['Teacher']] || '').trim();
      const typeStr = colIdx['Type'] > -1 ? String(r[colIdx['Type']] || '').trim() : '';
      if (!code || !tName) continue;

      if (!allCoCounts[code]) allCoCounts[code] = {};
      allCoCounts[code][tName] = (allCoCounts[code][tName] || 0) + 1;

      const isCoPlw = /co[\s-]*pl/i.test(typeStr);
      if (typeStr.toUpperCase().includes('CO') && !isCoPlw) {
        if (!mainCoCounts[code]) mainCoCounts[code] = {};
        mainCoCounts[code][tName] = (mainCoCounts[code][tName] || 0) + 1;
      }
    }
  }

  const originalTeacherByCode = {};
  Object.keys(allCoCounts).forEach((code) => {
    const freqObj = mainCoCounts[code] || allCoCounts[code];
    let bestTeacher = '';
    let bestCount = -1;
    Object.keys(freqObj).forEach((t) => {
      if (freqObj[t] > bestCount) {
        bestCount = freqObj[t];
        bestTeacher = t;
      }
    });
    originalTeacherByCode[code] = bestTeacher;
  });

  // Pass 2: Filter by date range and build email groups
  const tableHeaders = baseHeaders.concat(['Course Code', 'Original Teacher']);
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
    const courseCode = remarkColIdx > -1 ? extractCourseCode_(r[remarkColIdx]) : '';

    if (billSearch) {
      const hay = (bName + ' ' + sName + ' ' + courseCode).toLowerCase();
      if (!hay.includes(billSearch)) continue;
    }

    const typeStr = colIdx['Type'] > -1 ? String(r[colIdx['Type']] || '').trim() : '';
    const tName = colIdx['Teacher'] > -1 ? String(r[colIdx['Teacher']] || '').trim() : '';
    const sessNum = colIdx['Session'] > -1 ? parseRdSessionNum_(r[colIdx['Session']]) : null;
    if (sessionMin !== null && !isNaN(sessionMin)) {
      if (sessNum === null || sessNum < sessionMin) continue;
    }
    if (sessionMax !== null && !isNaN(sessionMax)) {
      if (sessNum === null || sessNum > sessionMax) continue;
    }

    const origTeacher = courseCode ? (originalTeacherByCode[courseCode] || '') : '';
    const isCoPlw = /co[\s-]*pl/i.test(typeStr);

    let key = '';
    if (groupingType === 'student') {
      key = sId + '|||' + sName;
    } else if (groupingType === 'bill_name') {
      key = bName || '(No Bill Name)';
    } else {
      key = sId + '|||' + sName + '|||' + bName;
    }

    if (!groupsMap[key]) {
      groupsMap[key] = {
        key: key,
        studentId: sId,
        studentName: sName,
        billName: bName,
        rows: [],
        teachersSet: {},
        teacherCounts: {},
        emailsSet: {},
        studentsSet: {},
        courseCodesSet: {},
        subNotesSet: {},
        hasCoPlw: false
      };
    }

    const cleanRow = baseHeaders.map((h) => {
      const idx = colIdx[h];
      if (idx === -1 || r[idx] === undefined) return '';
      if (h === 'Date') return dateStr;
      if (h === 'Start Time' || h === 'End Time') return formatRdTime_(r[idx]);
      return String(r[idx] === null ? '' : r[idx]).trim();
    });
    cleanRow.push(courseCode);
    cleanRow.push(origTeacher);

    groupsMap[key].rows.push(cleanRow);
    groupsMap[key].studentsSet[sId ? (sId + ' - ' + sName) : sName] = true;
    if (courseCode) groupsMap[key].courseCodesSet[courseCode] = true;
    totalRowsMatched++;

    if (isCoPlw) {
      groupsMap[key].hasCoPlw = true;
      if (origTeacher && tName && origTeacher.toLowerCase() !== tName.toLowerCase()) {
        groupsMap[key].subNotesSet[courseCode + ': Original teacher is ' + origTeacher + ' (covered by ' + tName + ')'] = true;
      }
    }

    if (tName) {
      groupsMap[key].teachersSet[tName] = true;
      groupsMap[key].teacherCounts[tName] = (groupsMap[key].teacherCounts[tName] || 0) + 1;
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
    const courseCodes = Object.keys(g.courseCodesSet).sort();
    const subNotes = Object.keys(g.subNotesSet).sort();
    const isMultiTeacher = teachers.length >= 2;

    g.rows.sort((a, b) => (a[2] + ' ' + a[9]).localeCompare(b[2] + ' ' + b[9]));

    let detectedType = 'other';
    if (g.hasCoPlw && isMultiTeacher) detectedType = 'both';
    else if (g.hasCoPlw) detectedType = 'co_plw';
    else if (isMultiTeacher) detectedType = 'multi_teacher';

    if (scenario === 'co_plw' && !g.hasCoPlw) return;
    if (scenario === 'multi_teacher' && !isMultiTeacher) return;
    if (scenario === 'both' && !(g.hasCoPlw && isMultiTeacher)) return;

    // Optional Teacher Lesson-Count Range filter (e.g. teacher has 1-3 lessons in this group)
    const hasMinTc = teacherCountMin !== null && !isNaN(teacherCountMin);
    const hasMaxTc = teacherCountMax !== null && !isNaN(teacherCountMax);
    if (hasMinTc || hasMaxTc) {
      const counts = Object.keys(g.teacherCounts).map((t) => g.teacherCounts[t]);
      const matchesCount = counts.some((c) => (!hasMinTc || c >= teacherCountMin) && (!hasMaxTc || c <= teacherCountMax));
      if (!matchesCount) return;
    }

    groups.push({
      key: g.key,
      studentId: g.studentId,
      studentName: g.studentName,
      billName: g.billName,
      students: students,
      teachers: teachers,
      teacherCounts: g.teacherCounts,
      emails: emails,
      courseCodes: courseCodes,
      subNotes: subNotes,
      hasCoPlw: g.hasCoPlw,
      isMultiTeacher: isMultiTeacher,
      detectedType: detectedType,
      rowCount: g.rows.length,
      headers: tableHeaders,
      rows: g.rows
    });
  });

  groups.sort((a, b) => (a.studentName || a.billName).localeCompare(b.studentName || b.billName));

  return {
    ok: true,
    sourceName: ss.getName(),
    monthTab: monthTab,
    totalRowsMatched: totalRowsMatched,
    groups: groups,
    unmatchedTeachers: Object.keys(unmatchedSet).sort()
  };
}

function buildRdHtmlTable_(headers, rows) {
  let html = '<table style="border-collapse:collapse;width:100%;font-size:12px;border:1px solid #ddd;">';
  html += '<tr style="background:#A60B2B;color:#fff;font-weight:bold;">';
  headers.forEach((h) => {
    html += '<th style="border:1px solid #ddd;padding:7px;text-align:left;">' + escapeHtmlServer_(h) + '</th>';
  });
  html += '</tr>';

  rows.forEach((row) => {
    html += '<tr>';
    row.forEach((cell) => {
      html += '<td style="border:1px solid #ddd;padding:7px;">' + escapeHtmlServer_(cell) + '</td>';
    });
    html += '</tr>';
  });
  html += '</table>';
  return html;
}

/**
 * Sends selected Report Dispatcher email groups.
 */
function sendReportDispatcherEmails(payload) {
  const items = Array.isArray(payload.items) ? payload.items : [];
  if (items.length === 0) throw new Error('No email groups selected.');

  const ccList = String(payload.ccList || '').trim();
  const tz = Session.getScriptTimeZone() || 'Asia/Hong_Kong';
  const timestamp = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm');
  const isTestMode = getTestMode_();

  const props = PropertiesService.getUserProperties();
  let sentLog = {};
  const rawSent = props.getProperty('RD_SENT_LOG');
  if (rawSent) {
    try { sentLog = JSON.parse(rawSent); } catch (e) {}
  }

  let sentCount = 0;
  let skippedCount = 0;
  const results = [];

  items.forEach((item) => {
    const toField = (item.emails || []).filter(Boolean).join(',');
    if (!toField) {
      skippedCount++;
      results.push({ key: item.key, ok: false, status: 'Skipped: No matched teacher email', isTest: isTestMode });
      return;
    }

    const includeTable = item.includeTable !== false;
    const hasTableData = Array.isArray(item.headers) && item.headers.length > 0 && Array.isArray(item.rows) && item.rows.length > 0;
    const tableHtml = (includeTable && hasTableData) ? buildRdHtmlTable_(item.headers, item.rows) : '';
    const bodyHtml = escapeHtmlServer_(item.body || '').replace(/\n/g, '<br>');
    const contextStr = escapeHtmlServer_((item.students || []).join(', '));

    const mailOptions = {
      to: toField,
      subject: String(item.subject || '').trim(),
      htmlBody: `
        <div style="font-family:Arial,sans-serif;color:#1f2937;line-height:1.6;font-size:13.5px;">
          <p>${bodyHtml}</p>
          ${tableHtml}
          <br>
          <p style="font-size:11px;color:#6b7280;">Context: ${contextStr} | Generated: ${timestamp}</p>
        </div>`
    };
    if (ccList) mailOptions.cc = ccList;

    try {
      const sendRes = sendHubEmail_(mailOptions);
      const statusText = sendRes.isTest ? ('Test Sent: ' + timestamp) : ('Sent: ' + timestamp);
      if (!sendRes.isTest) {
        sentLog[item.key] = statusText;
      }
      sentCount++;
      results.push({ key: item.key, ok: true, status: statusText, isTest: sendRes.isTest });
    } catch (err) {
      skippedCount++;
      results.push({ key: item.key, ok: false, status: 'Error: ' + (err.message || 'Send failed'), isTest: isTestMode });
    }
  });

  if (!isTestMode) {
    props.setProperty('RD_SENT_LOG', JSON.stringify(sentLog));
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
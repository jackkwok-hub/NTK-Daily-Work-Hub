/**
 * NTK Daily Work Hub - Script 2: Course Enrollment Analysis (Reads KLN Student Base, Saves to 2026-27 KLN Course analysis)
 */
const TARGET_ANALYSIS_SHEET_ID = '1-f8KxfCQwyVJ1IEJvTXuNt76nqKY3oWo1VTK-SCOnXM';

function extractStudentBaseId_(input) {
  const raw = String(input || '').trim();
  if (!raw) throw new Error('Please paste your KLN Student Base Google Sheet URL or ID.');
  const match = raw.match(/\/spreadsheets\/d\/([a-zA-Z0-9-_]+)/);
  if (match && match[1]) return match[1];
  if (/^[a-zA-Z0-9-_]{20,}$/.test(raw)) return raw;
  throw new Error('Invalid Google Sheet URL or ID.');
}

function getEnrollmentConfig() {
  const props = PropertiesService.getUserProperties();
  return {
    studentBaseUrl: props.getProperty('STUDENT_BASE_URL') || '',
    studentBaseId: props.getProperty('STUDENT_BASE_ID') || ''
  };
}

function connectStudentBase(urlOrId) {
  const sheetId = extractStudentBaseId_(urlOrId);
  const ss = SpreadsheetApp.openById(sheetId);

  const props = PropertiesService.getUserProperties();
  props.setProperty('STUDENT_BASE_ID', sheetId);
  props.setProperty('STUDENT_BASE_URL', ss.getUrl());

  const monthRegex = /^\d{4}-\d{2}$/;
  const months = ss.getSheets()
    .map((s) => s.getName())
    .filter((name) => monthRegex.test(name))
    .sort();

  if (months.length < 2) {
    throw new Error('Connected to "' + ss.getName() + '", but found fewer than two YYYY-MM tabs.');
  }

  return {
    ok: true,
    sheetId: sheetId,
    sheetName: ss.getName(),
    sheetUrl: ss.getUrl(),
    months: months
  };
}

function getCourseCategory_(billName) {
  const b = String(billName || '').toLowerCase().trim();
  if (b.includes('drilling')) return 'DRILLING';
  if (b.includes('regular')) return 'REGULAR';
  if (/october|winter|spring|summer|easter|christmas|intensive/.test(b)) return 'INTENSIVE';
  return 'OTHER';
}

function getDepartmentName_(remark, subject) {
  const rem = String(remark || '').toUpperCase();
  const sub = String(subject || '').toUpperCase();

  if (rem.includes('-MAT-') || rem.includes('-COM-') || sub.includes('MATH') || sub.includes('COMPUTER')) return 'Mathematics';
  if (rem.includes('-ECO-') || sub.includes('ECONOM') || sub.includes('BUSINESS')) return 'Economics';
  if (rem.includes('-BIO-') || sub.includes('BIOLOGY')) return 'Biology';
  if (rem.includes('-CHE-') || sub.includes('CHEMISTRY')) return 'Chemistry';
  if (rem.includes('-PHY-') || sub.includes('PHYSIC')) return 'Physics';
  if (rem.includes('-ENG-') || sub.includes('ENG')) return 'English';
  if (rem.includes('-CHI-') || sub.includes('CHINESE')) return 'Chinese';
  if (rem.includes('-SCI-') || sub.includes('SCIENCE')) return 'Science';
  return 'Other';
}

function getProgramName_(systemStr) {
  const sys = String(systemStr || '').toUpperCase();
  if (sys.includes('IB')) return 'IB';
  if (sys.includes('UK')) return 'UK';
  if (sys.includes('GEN') || sys.includes('CORE') || sys.includes('US')) return 'Core';
  return 'Other';
}

function extractCourseDataFromSheet_(sheet, monthLabel) {
  const data = sheet.getDataRange().getValues();
  if (data.length < 2) return [];

  const headers = data[0].map((h) => String(h || '').trim().toLowerCase());
  const col = {
    campus: headers.indexOf('campus'),
    studentId: headers.indexOf('student id'),
    studentName: headers.indexOf('student name'),
    rewardName: headers.indexOf('reward name'),
    billName: headers.indexOf('bill name'),
    teacher: headers.indexOf('teacher'),
    session: headers.indexOf('session'),
    lessonRemarks: headers.indexOf('lesson remarks'),
    handledBy: headers.indexOf('handled by'),
    type: headers.indexOf('type'),
    system: headers.indexOf('system'),
    level: headers.indexOf('level'),
    subject: headers.indexOf('subject')
  };

  if (col.type === -1 || col.lessonRemarks === -1) {
    throw new Error('Missing required columns ("Type" or "Lesson Remarks") in tab "' + monthLabel + '".');
  }

  const extracted = [];
  const remarkRegex = /(?:HK|KL)-\d{4}-[A-Z]{3}-\d{4}-\d{2}-[A-Z]/i;

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const typeVal = String(row[col.type] || '');

    if (typeVal.toUpperCase().includes('CO')) {
      const rawRemark = String(row[col.lessonRemarks] || '').trim();
      const match = rawRemark.match(remarkRegex);
      const cleanRemark = match ? match[0].toUpperCase() : rawRemark;
      if (!cleanRemark) continue;

      extracted.push({
        month: monthLabel,
        campus: col.campus > -1 ? (row[col.campus] || '') : '',
        studentId: col.studentId > -1 ? (row[col.studentId] || '') : '',
        studentName: col.studentName > -1 ? (row[col.studentName] || '') : '',
        rewardName: col.rewardName > -1 ? (row[col.rewardName] || 'N.A.') : 'N.A.',
        billName: col.billName > -1 ? String(row[col.billName] || '') : '',
        teacher: col.teacher > -1 ? String(row[col.teacher] || '') : '',
        session: col.session > -1 ? String(row[col.session] || '') : '',
        rawRemark: rawRemark,
        lessonRemark: cleanRemark,
        handledBy: col.handledBy > -1 ? (row[col.handledBy] || '') : '',
        system: col.system > -1 ? String(row[col.system] || '') : '',
        level: col.level > -1 ? String(row[col.level] || '') : '',
        subject: col.subject > -1 ? String(row[col.subject] || '') : ''
      });
    }
  }
  return extracted;
}

function analyzeMonthlyCourses_(extractedRows) {
  const courseMap = {};

  extractedRows.forEach((row) => {
    const rem = row.lessonRemark;
    if (!courseMap[rem]) {
      courseMap[rem] = {
        lessonRemark: rem,
        billName: row.billName,
        system: row.system,
        level: row.level,
        subject: row.subject,
        sessionCounts: {},
        teacherCounts: {}
      };
    }

    const teacher = row.teacher || 'Unassigned';
    courseMap[rem].teacherCounts[teacher] = (courseMap[rem].teacherCounts[teacher] || 0) + 1;

    const sess = row.session || '1';
    courseMap[rem].sessionCounts[sess] = (courseMap[rem].sessionCounts[sess] || 0) + 1;
  });

  const summary = {};
  for (const rem in courseMap) {
    const c = courseMap[rem];
    let maxEnrollment = 0;
    for (const sess in c.sessionCounts) {
      if (c.sessionCounts[sess] > maxEnrollment) maxEnrollment = c.sessionCounts[sess];
    }

    let mainTeacher = '';
    let maxTeacherFreq = -1;
    for (const t in c.teacherCounts) {
      if (c.teacherCounts[t] > maxTeacherFreq) {
        maxTeacherFreq = c.teacherCounts[t];
        mainTeacher = t;
      }
    }

    summary[rem] = {
      lessonRemark: rem,
      billName: c.billName,
      system: c.system,
      level: c.level,
      subject: c.subject,
      teacher: mainTeacher,
      maxEnrollment: maxEnrollment
    };
  }

  return summary;
}

function buildBreakdownStats_(groupOrder, groupMap, m1Courses, m2Courses) {
  const rows = [];
  groupOrder.forEach((grp) => {
    const list = groupMap[grp] || [];
    if (list.length === 0) return;

    const totalCourses = list.length;
    let m1Total = 0, m2Total = 0, m1Active = 0, m2Active = 0, drops = 0, adds = 0;

    list.forEach((rem) => {
      const c1 = (m1Courses[rem] && m1Courses[rem].maxEnrollment) || 0;
      const c2 = (m2Courses[rem] && m2Courses[rem].maxEnrollment) || 0;
      m1Total += c1;
      m2Total += c2;
      if (c1 > 0) m1Active++;
      if (c2 > 0) m2Active++;
      const diff = c2 - c1;
      if (diff < 0) drops += Math.abs(diff);
      if (diff > 0) adds += diff;
    });

    const netChange = m2Total - m1Total;
    const netDropRate = m1Total > 0 ? ((m1Total - m2Total) / m1Total * 100).toFixed(2) + '%' : '0.00%';
    const grossDropRate = m1Total > 0 ? ((drops / m1Total) * 100).toFixed(2) + '%' : '0.00%';
    const m1Avg = (totalCourses > 0 ? (m1Total / totalCourses).toFixed(2) : '0.00') + ' / ' + (m1Active > 0 ? (m1Total / m1Active).toFixed(2) : '0.00');
    const m2Avg = (totalCourses > 0 ? (m2Total / totalCourses).toFixed(2) : '0.00') + ' / ' + (m2Active > 0 ? (m2Total / m2Active).toFixed(2) : '0.00');

    let detail = '0 changes';
    if (drops > 0 && adds > 0) detail = drops + ' drops, ' + adds + ' adds';
    else if (drops > 0) detail = drops + ' drops';
    else if (adds > 0) detail = adds + ' adds';

    rows.push({
      group: grp,
      totalCourses: totalCourses,
      m1Total: m1Total,
      m2Total: m2Total,
      m1Avg: m1Avg,
      m2Avg: m2Avg,
      netChange: netChange,
      netDropRate: netDropRate,
      grossDropRate: grossDropRate,
      grossDetail: detail,
      drops: drops,
      adds: adds
    });
  });
  return rows;
}

function computeEnrollmentDataset_(sheetUrlOrId, month1, month2, filterType) {
  const sheetId = extractStudentBaseId_(sheetUrlOrId);
  const ss = SpreadsheetApp.openById(sheetId);

  const s1 = ss.getSheetByName(month1);
  const s2 = ss.getSheetByName(month2);
  if (!s1 || !s2) {
    throw new Error('Could not find tabs "' + month1 + '" and "' + month2 + '" in "' + ss.getName() + '".');
  }

  const m1Raw = extractCourseDataFromSheet_(s1, month1);
  const m2Raw = extractCourseDataFromSheet_(s2, month2);

  const filterFn = (row) => filterType === 'ALL' ? true : getCourseCategory_(row.billName) === filterType;
  const m1Filtered = m1Raw.filter(filterFn);
  const m2Filtered = m2Raw.filter(filterFn);

  const m1Courses = analyzeMonthlyCourses_(m1Filtered);
  const m2Courses = analyzeMonthlyCourses_(m2Filtered);

  const allRemarks = Array.from(new Set([...Object.keys(m1Courses), ...Object.keys(m2Courses)])).sort();

  const programOrder = ['IB', 'Core', 'UK', 'Other'];
  const programGroups = { IB: [], Core: [], UK: [], Other: [] };

  const deptOrder = ['Mathematics', 'Economics', 'Biology', 'Chemistry', 'Physics', 'English', 'Chinese', 'Science', 'Other'];
  const deptGroups = {};
  deptOrder.forEach((d) => { deptGroups[d] = []; });

  let m1ActiveCount = 0, m2ActiveCount = 0, m1TotalStudents = 0, m2TotalStudents = 0, grossDrops = 0, grossAdds = 0;
  const courses = [];

  allRemarks.forEach((rem) => {
    const d1 = m1Courses[rem] || { maxEnrollment: 0, teacher: '', billName: '', level: '', system: '', subject: '' };
    const d2 = m2Courses[rem] || { maxEnrollment: 0, teacher: '', billName: '', level: '', system: '', subject: '' };

    const billName = d1.billName || d2.billName;
    const teacher = d1.teacher || d2.teacher;
    const level = d1.level || d2.level;
    const system = d1.system || d2.system;
    const subject = d1.subject || d2.subject;
    const max1 = d1.maxEnrollment || 0;
    const max2 = d2.maxEnrollment || 0;
    const diff = max2 - max1;

    const prog = getProgramName_(system);
    const dept = getDepartmentName_(rem, subject);

    programGroups[prog].push(rem);
    if (!deptGroups[dept]) deptGroups[dept] = [];
    deptGroups[dept].push(rem);

    if (max1 > 0) m1ActiveCount++;
    if (max2 > 0) m2ActiveCount++;
    m1TotalStudents += max1;
    m2TotalStudents += max2;
    if (diff < 0) grossDrops += Math.abs(diff);
    if (diff > 0) grossAdds += diff;

    courses.push({
      lessonRemark: rem,
      billName: billName,
      teacher: teacher,
      level: level,
      program: prog,
      department: dept,
      max1: max1,
      max2: max2,
      diff: diff
    });
  });

  const totalCourses = allRemarks.length;
  const netStudents = m2TotalStudents - m1TotalStudents;
  const netDropRate = m1TotalStudents > 0 ? ((m1TotalStudents - m2TotalStudents) / m1TotalStudents * 100).toFixed(2) + '%' : '0.00%';
  const grossDropRate = m1TotalStudents > 0 ? ((grossDrops / m1TotalStudents) * 100).toFixed(2) + '%' : '0.00%';

  const overview = {
    totalCourses: totalCourses,
    m1ActiveCount: m1ActiveCount,
    m2ActiveCount: m2ActiveCount,
    m1TotalStudents: m1TotalStudents,
    m2TotalStudents: m2TotalStudents,
    m1AvgAll: totalCourses > 0 ? (m1TotalStudents / totalCourses).toFixed(2) : '0.00',
    m1AvgActive: m1ActiveCount > 0 ? (m1TotalStudents / m1ActiveCount).toFixed(2) : '0.00',
    m2AvgAll: totalCourses > 0 ? (m2TotalStudents / totalCourses).toFixed(2) : '0.00',
    m2AvgActive: m2ActiveCount > 0 ? (m2TotalStudents / m2ActiveCount).toFixed(2) : '0.00',
    netStudents: netStudents,
    netDropRate: netDropRate,
    grossDrops: grossDrops,
    grossAdds: grossAdds,
    grossDropRate: grossDropRate
  };

  return {
    sourceName: ss.getName(),
    month1: month1,
    month2: month2,
    filterType: filterType,
    overview: overview,
    programOrder: programOrder,
    programGroups: programGroups,
    programBreakdown: buildBreakdownStats_(programOrder, programGroups, m1Courses, m2Courses),
    deptOrder: deptOrder,
    deptGroups: deptGroups,
    deptBreakdown: buildBreakdownStats_(deptOrder, deptGroups, m1Courses, m2Courses),
    courses: courses,
    m1Courses: m1Courses,
    m2Courses: m2Courses,
    allRemarks: allRemarks,
    extractedRows: m1Raw.concat(m2Raw)
  };
}

function runEnrollmentAnalysis(payload) {
  const cfg = getEnrollmentConfig();
  const sheetUrlOrId = payload.sheetUrlOrId || cfg.studentBaseId;
  const month1 = String(payload.month1 || '').trim();
  const month2 = String(payload.month2 || '').trim();
  const filterType = String(payload.filterType || 'ALL').toUpperCase();

  if (!month1 || !month2) throw new Error('Please select both Month 1 and Month 2.');
  if (month1 === month2) throw new Error('Please select two different months to compare.');

  const ds = computeEnrollmentDataset_(sheetUrlOrId, month1, month2, filterType);
  return {
    ok: true,
    sourceName: ds.sourceName,
    month1: ds.month1,
    month2: ds.month2,
    filterType: ds.filterType,
    overview: ds.overview,
    programBreakdown: ds.programBreakdown,
    deptBreakdown: ds.deptBreakdown,
    courses: ds.courses
  };
}

/**
 * Saves Tracker, Dept, and Extracted_Course_Data directly into 2026-27 KLN Course analysis.
 */
function saveEnrollmentToAnalysisSheet(payload) {
  const cfg = getEnrollmentConfig();
  const sheetUrlOrId = payload.sheetUrlOrId || cfg.studentBaseId;
  const month1 = String(payload.month1 || '').trim();
  const month2 = String(payload.month2 || '').trim();
  const filterType = String(payload.filterType || 'ALL').toUpperCase();

  if (!month1 || !month2) throw new Error('Please select both Month 1 and Month 2.');
  if (month1 === month2) throw new Error('Please select two different months to compare.');

  const ds = computeEnrollmentDataset_(sheetUrlOrId, month1, month2, filterType);
  const targetSs = SpreadsheetApp.openById(TARGET_ANALYSIS_SHEET_ID);

  const suffix = filterType === 'ALL' ? '' : ' - ' + filterType.charAt(0) + filterType.slice(1).toLowerCase();
  const trackerTabName = 'Tracker (' + month1 + ' vs ' + month2 + ')' + suffix;
  const deptTabName = 'Dept (' + month1 + ' vs ' + month2 + ')' + suffix;

  writeGroupedTrackerTab_(targetSs, trackerTabName, 'Course Enrollment Tracker (' + month1 + ' vs ' + month2 + ')' + suffix, month1, month2, ds.programOrder, ds.programGroups, ds.m1Courses, ds.m2Courses, ds.overview, ds.programBreakdown, 'Program', '#D9E1F2');
  writeGroupedTrackerTab_(targetSs, deptTabName, 'Enrollment Tracker by Department (' + month1 + ' vs ' + month2 + ')' + suffix, month1, month2, ds.deptOrder, ds.deptGroups, ds.m1Courses, ds.m2Courses, ds.overview, ds.deptBreakdown, 'Department', '#B4C6E7');
  syncExtractedTabForMonths_(targetSs, [month1, month2], ds.extractedRows);

  return {
    ok: true,
    name: targetSs.getName(),
    url: targetSs.getUrl(),
    tabs: [trackerTabName, deptTabName, 'Extracted_Course_Data']
  };
}

function writeGroupedTrackerTab_(ss, tabName, titleText, m1, m2, groupOrder, groupMap, m1Courses, m2Courses, overview, breakdown, groupLabel, headerBg) {
  let sheet = ss.getSheetByName(tabName);
  if (!sheet) {
    sheet = ss.insertSheet(tabName);
  } else {
    sheet.clear();
    sheet.clearConditionalFormatRules();
  }

  let currentRow = 1;
  sheet.getRange(currentRow, 1).setValue(titleText).setFontSize(14).setFontWeight('bold');
  currentRow += 2;

  const diffRanges = [];

  groupOrder.forEach((grp) => {
    const list = groupMap[grp] || [];
    if (list.length === 0) return;

    sheet.getRange(currentRow, 1).setValue(grp).setFontSize(13).setFontWeight('bold');
    currentRow++;

    const headers = ['Lesson remark', 'Bill name', 'Teacher', 'Level', m1 + ' Max', m2 + ' Max', 'Diff.'];
    sheet.getRange(currentRow, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground(headerBg);
    currentRow++;

    const startDataRow = currentRow;
    const tableData = [];

    list.forEach((rem) => {
      const d1 = m1Courses[rem] || { maxEnrollment: 0, teacher: '', billName: '', level: '' };
      const d2 = m2Courses[rem] || { maxEnrollment: 0, teacher: '', billName: '', level: '' };
      tableData.push([
        rem,
        d1.billName || d2.billName,
        d1.teacher || d2.teacher,
        d1.level || d2.level,
        d1.maxEnrollment || 0,
        d2.maxEnrollment || 0,
        '=F' + currentRow + '-E' + currentRow
      ]);
      currentRow++;
    });

    sheet.getRange(startDataRow, 1, tableData.length, headers.length).setValues(tableData);
    diffRanges.push(sheet.getRange(startDataRow, 7, tableData.length, 1));
    currentRow += 2;
  });

  if (diffRanges.length > 0) {
    const rulePos = SpreadsheetApp.newConditionalFormatRule()
      .whenNumberGreaterThan(0)
      .setBackground('#C6EFCE')
      .setFontColor('#006100')
      .setRanges(diffRanges)
      .build();
    const ruleNeg = SpreadsheetApp.newConditionalFormatRule()
      .whenNumberLessThan(0)
      .setBackground('#FFC7CE')
      .setFontColor('#9C0006')
      .setRanges(diffRanges)
      .build();
    sheet.setConditionalFormatRules([rulePos, ruleNeg]);
  }

  // Summary Overview at Column O (Col 15)
  let r = 1;
  const col = 15;
  sheet.getRange(r, col).setValue('1. Summary Overview (All Courses Combined)').setFontWeight('bold');
  r++;
  sheet.getRange(r, col, 1, 3).setValues([['Metric', 'All Courses Listed (' + overview.totalCourses + ' Total)', 'Active Courses Only*']]).setFontWeight('bold').setBackground('#EFEFEF');
  r++;

  const netText = overview.netDropRate + ' (' + (overview.netStudents > 0 ? '+' : '') + overview.netStudents + ' net students)';
  const grossText = overview.grossDropRate + ' (' + overview.grossDrops + ' drops / ' + overview.m1TotalStudents + ' ' + m1 + ' students)';
  const overviewRows = [
    ['Total ' + m1 + ' Enrollment', overview.m1TotalStudents, overview.m1TotalStudents + ' (across ' + overview.m1ActiveCount + ' active courses)'],
    ['Total ' + m2 + ' Enrollment', overview.m2TotalStudents, overview.m2TotalStudents + ' (across ' + overview.m2ActiveCount + ' active courses)'],
    ['Avg. Enrollment per Course (' + m1 + ')', overview.m1AvgAll, overview.m1AvgActive],
    ['Avg. Enrollment per Course (' + m2 + ')', overview.m2AvgAll, overview.m2AvgActive],
    ['Net Enrollment Drop Rate', netText, netText],
    ['Gross Student Drop Rate', grossText, grossText]
  ];
  sheet.getRange(r, col, overviewRows.length, 3).setValues(overviewRows);
  r += overviewRows.length + 2;

  sheet.getRange(r, col).setValue('2. Breakdown by ' + groupLabel).setFontWeight('bold');
  r++;
  const bHeaders = [groupLabel, 'Total Courses', m1 + ' Total', m2 + ' Total', m1 + ' Avg', m2 + ' Avg (All / Active)', 'Net Change', 'Net Drop Rate', 'Gross Drop Rate*'];
  sheet.getRange(r, col, 1, bHeaders.length).setValues([bHeaders]).setFontWeight('bold').setBackground('#EFEFEF');
  r++;

  const bRows = breakdown.map((b) => [
    b.group, b.totalCourses, b.m1Total, b.m2Total, b.m1Avg, b.m2Avg, b.netChange, b.netDropRate, b.grossDropRate + ' (' + b.grossDetail + ')'
  ]);

  let totDetail = '0 changes';
  if (overview.grossDrops > 0 && overview.grossAdds > 0) totDetail = overview.grossDrops + ' drops, ' + overview.grossAdds + ' adds';
  else if (overview.grossDrops > 0) totDetail = overview.grossDrops + ' drops';
  else if (overview.grossAdds > 0) totDetail = overview.grossAdds + ' adds';

  bRows.push([
    'Total',
    overview.totalCourses,
    overview.m1TotalStudents,
    overview.m2TotalStudents,
    overview.m1AvgAll + ' / ' + overview.m1AvgActive,
    overview.m2AvgAll + ' / ' + overview.m2AvgActive,
    overview.netStudents,
    overview.netDropRate,
    overview.grossDropRate + ' (' + totDetail + ')'
  ]);

  sheet.getRange(r, col, bRows.length, bHeaders.length).setValues(bRows);
  sheet.getRange(r + bRows.length - 1, col, 1, bHeaders.length).setFontWeight('bold');
  sheet.autoResizeColumns(1, 23);
}

/**
 * Replaces only the two target months inside Extracted_Course_Data while preserving all other months.
 */
function syncExtractedTabForMonths_(ss, targetMonths, freshRows) {
  const headers = ['Month', 'Campus', 'Student ID', 'Student Name', 'Reward Name', 'Bill Name', 'Teacher', 'Session', 'Lesson Remarks', 'Handled By'];
  let sheet = ss.getSheetByName('Extracted_Course_Data');
  if (!sheet) {
    sheet = ss.insertSheet('Extracted_Course_Data');
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#EFEFEF');
  }

  const existingData = sheet.getDataRange().getValues();
  const keptRows = [];
  if (existingData.length > 1) {
    for (let i = 1; i < existingData.length; i++) {
      const rowMonth = String(existingData[i][0] || '').trim();
      if (!targetMonths.includes(rowMonth)) {
        keptRows.push(existingData[i]);
      }
    }
  }

  freshRows.forEach((r) => {
    keptRows.push([
      r.month, r.campus, r.studentId, r.studentName, r.rewardName,
      r.billName, r.teacher, r.session, r.rawRemark, r.handledBy
    ]);
  });

  sheet.clearContents();
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#EFEFEF');
  if (keptRows.length > 0) {
    sheet.getRange(2, 1, keptRows.length, headers.length).setValues(keptRows);
  }
  sheet.autoResizeColumns(1, headers.length);
}
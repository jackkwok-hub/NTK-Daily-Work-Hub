/**
 * NTK Daily Work Hub - Tab 3 Extension: Drop Reason Investigator & ES Quick-Log
 */

function classifyDropReason_(reasonText, academicText, esText) {
  const combined = [reasonText, academicText, esText]
    .map((v) => String(v || '').toLowerCase().trim())
    .join(' ');

  if (!combined.trim()) {
    return {
      macroArea: 'Area 2: Controllable Attrition & Operational',
      category: 'Unclassified / Missing Info',
      isNonChurn: false,
      isControllable: true
    };
  }

  // Non-Churn / Internal Movements
  if (/\bsub\b|substitute|substituting|cover lesson|covering for/.test(combined)) {
    return {
      macroArea: 'Internal / Non-Churn',
      category: 'Substitute Lesson',
      isNonChurn: true,
      isControllable: false
    };
  }
  if (/changed teacher|switch(ed)? teacher|change(d)? to|switch(ed)? back to 1|switch(ed)? to (pl|1-to-1|1 to 1|private)|changing from co to pl|changing from pl to co|moved to/.test(combined)) {
    return {
      macroArea: 'Internal / Non-Churn',
      category: 'Switched Teacher / Format',
      isNonChurn: true,
      isControllable: false
    };
  }

  // Area 1: Natural Completion (Expected)
  if (/boarding|uk school|overseas|back to uk|abroad|going back to school/.test(combined)) {
    return {
      macroArea: 'Area 1: Natural Completion',
      category: 'Boarding School / Abroad',
      isNonChurn: false,
      isControllable: false
    };
  }
  if (/finished (test|exam|his exam|her exam)|exam(s)? (ended|over|done|finished)|ia\/ee|ia |ee |one-off|one off/.test(combined)) {
    return {
      macroArea: 'Area 1: Natural Completion',
      category: 'Finished Test / Exam',
      isNonChurn: false,
      isControllable: false
    };
  }
  if (/intensive|summer course|winter course|oct(ober)? intensive|trial|finished (his |her )?(lesson )?package|course ended|graduated/.test(combined)) {
    return {
      macroArea: 'Area 1: Natural Completion',
      category: 'Finished Course / Intensive / Trial',
      isNonChurn: false,
      isControllable: false
    };
  }

  // Area 2: Controllable Attrition & Operational Issues
  if (/budget|expensive|cost|price|fee|financial|limited/.test(combined)) {
    return {
      macroArea: 'Area 2: Controllable Attrition & Operational',
      category: 'Budget & Financial',
      isNonChurn: false,
      isControllable: true
    };
  }
  if (/schedule|timetable|timeslot|time slot|conflict|clash|too busy|other activities|time management|too much|harsh|far away|distance/.test(combined)) {
    return {
      macroArea: 'Area 2: Controllable Attrition & Operational',
      category: 'Schedule & Time Management',
      isNonChurn: false,
      isControllable: true
    };
  }
  if (/not suitable|doesn't work|didn't match|syllabus|accent|pace|slow|fast|teaching style|format|focus (on|in) another|drop(ped)? ib/.test(combined)) {
    return {
      macroArea: 'Area 2: Controllable Attrition & Operational',
      category: 'Teaching Fit / Syllabus Mismatch',
      isNonChurn: false,
      isControllable: true
    };
  }
  if (/break|pause|rejoin|resume|back later|come back|waiting list|next month|nov|dec|jan/.test(combined)) {
    return {
      macroArea: 'Area 2: Controllable Attrition & Operational',
      category: 'Temporary Break / Resuming Later',
      isNonChurn: false,
      isControllable: true
    };
  }
  if (/confident|comfortable|self[- ]?study|study by (himself|herself)|can handle|caught up|no longer need|doesn't need/.test(combined)) {
    return {
      macroArea: 'Area 2: Controllable Attrition & Operational',
      category: 'Academic Progression (Self-Study)',
      isNonChurn: false,
      isControllable: false
    };
  }

  return {
    macroArea: 'Area 2: Controllable Attrition & Operational',
    category: 'Unclassified / Missing Info',
    isNonChurn: false,
    isControllable: true
  };
}

/**
 * Reads the selected master tab & period and returns all dropped student records
 * with auto-classified drop reasons, Academic vs ES remarks, and hours lost.
 */
function investigateDropReasons(payload) {
  const sheetId = extractAnySheetId_(payload.masterSheetUrl);
  const tabName = String(payload.tabName || '').trim();
  const targetPeriodInput = String(payload.targetPeriod || '').trim();
  const targetPeriod = cleanCommentText_(targetPeriodInput);

  if (!tabName) throw new Error('Please select a target tab first.');
  if (!targetPeriod) throw new Error('Please select a comparison period first.');

  const ss = SpreadsheetApp.openById(sheetId);
  const sheet = ss.getSheetByName(tabName);
  if (!sheet) throw new Error('Tab "' + tabName + '" not found.');

  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) throw new Error('No data rows found in tab: ' + tabName);

  const headers = data[0].map((h) => cleanCommentText_(h));
  const findCol = (predicates, fallback) => {
    const idx = headers.findIndex((h) => predicates.some((p) => h.includes(p)));
    return idx !== -1 ? idx : fallback;
  };

  const col = {
    month: findCol(['month'], 0),
    team: findCol(['team', 'dept'], 1),
    teacher: findCol(['teacher'], 2),
    studentId: findCol(['student id'], 3),
    studentName: findCol(['student name'], 4),
    hours: findCol(['total hours', 'hours'], 8),
    type: findCol(['type'], 9),
    inNext: findCol(['in next', 'in nov', 'in dec', 'in jan', 'in feb', 'in mar', 'in oct'], 11),
    reasons: findCol(['reasons', 'reason'], 13),
    academic: findCol(['remarks - from academic', 'comments from academic', 'academic'], 14),
    esHandler: findCol(['handled by', 'es handler'], -1),
    esRemark: findCol(['remarks - from es', 'es remark', 'from es'], 16)
  };

  // Exact match for standalone "es" column if esHandler not found
  if (col.esHandler === -1) {
    col.esHandler = headers.findIndex((h) => h === 'es');
  }

  const rows = [];

  for (let i = 1; i < data.length; i++) {
    const r = data[i];
    const rowPeriod = cleanCommentText_(r[col.month]);
    if (rowPeriod !== targetPeriod) continue;

    // Only include actual drops (inNext === FALSE) when that column has TRUE/FALSE values
    if (col.inNext !== -1 && col.inNext < r.length) {
      const nextVal = String(r[col.inNext] || '').trim().toUpperCase();
      if (nextVal === 'TRUE') continue;
    }

    const teacher = String(r[col.teacher] || '').trim();
    const studentId = String(r[col.studentId] || '').trim();
    const studentName = String(r[col.studentName] || '').trim();
    if (!teacher && !studentId && !studentName) continue;

    const team = col.team !== -1 ? String(r[col.team] || '').trim() : '';
    const rawHours = col.hours !== -1 ? parseFloat(r[col.hours]) : 0;
    const hours = isNaN(rawHours) ? 0 : rawHours;
    const lessonType = col.type !== -1 ? String(r[col.type] || '').trim() : '';
    const reasonText = col.reasons !== -1 ? String(r[col.reasons] || '').trim() : '';
    const academicRemark = col.academic !== -1 ? String(r[col.academic] || '').trim() : '';
    const esHandler = col.esHandler !== -1 ? String(r[col.esHandler] || '').trim() : '';
    const esRemark = col.esRemark !== -1 ? String(r[col.esRemark] || '').trim() : '';

    const cls = classifyDropReason_(reasonText, academicRemark, esRemark);

    rows.push({
      rowNumber: i + 1,
      team: team,
      teacher: teacher || 'Unassigned',
      studentId: studentId,
      studentName: studentName,
      hours: hours,
      lessonType: lessonType || 'N/A',
      reasonText: reasonText,
      academicRemark: academicRemark,
      esHandler: esHandler,
      esRemark: esRemark,
      macroArea: cls.macroArea,
      category: cls.category,
      isNonChurn: cls.isNonChurn,
      isControllable: cls.isControllable,
      missingAcademic: academicRemark === '',
      missingEs: esRemark === ''
    });
  }

  return {
    ok: true,
    masterName: ss.getName(),
    masterUrl: ss.getUrl(),
    tabName: tabName,
    period: targetPeriodInput,
    rows: rows
  };
}

/**
 * Appends a date-stamped ES follow-up note directly to the Remarks - From ES column.
 */
function saveDropEsQuickLog(payload) {
  const sheetId = extractAnySheetId_(payload.masterSheetUrl);
  const tabName = String(payload.tabName || '').trim();
  const rowNumber = Number(payload.rowNumber);
  const callStatus = String(payload.callStatus || '').trim();
  const newRemark = String(payload.newRemark || '').trim();

  if (!rowNumber || rowNumber < 2) throw new Error('Invalid row number.');
  if (!newRemark) throw new Error('Please enter a short ES follow-up note.');

  const ss = SpreadsheetApp.openById(sheetId);
  const sheet = ss.getSheetByName(tabName);
  if (!sheet) throw new Error('Tab "' + tabName + '" not found.');

  const lastCol = sheet.getLastColumn();
  const headers = sheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map((h) => cleanCommentText_(h));
  let esColIdx = headers.findIndex((h) => h.includes('remarks - from es') || h.includes('from es') || h.includes('es remark'));
  if (esColIdx === -1) esColIdx = lastCol - 1;

  const targetCell = sheet.getRange(rowNumber, esColIdx + 1);
  const existingText = String(targetCell.getDisplayValue() || '').trim();
  const tz = Session.getScriptTimeZone() || 'Asia/Hong_Kong';
  const dateStamp = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const entry = '[' + dateStamp + ' | ' + callStatus + '] ' + newRemark;
  const updatedText = existingText ? (existingText + '\n' + entry) : entry;

  targetCell.setValue(updatedText);
  targetCell.setWrap(true);

  return {
    ok: true,
    rowNumber: rowNumber,
    updatedText: updatedText,
    message: 'Saved ES follow-up note to Row ' + rowNumber + '.'
  };
}

/**
 * Writes a formatted Drop Reason Summary + Teacher Impact tab into the Master Sheet.
 */
function saveDropSummaryToMaster(payload) {
  const sheetId = extractAnySheetId_(payload.masterSheetUrl);
  const tabName = String(payload.tabName || '').trim();
  const period = String(payload.period || '').trim();
  const excludeNonChurn = Boolean(payload.excludeNonChurn);
  const categoryRows = Array.isArray(payload.categoryRows) ? payload.categoryRows : [];
  const teacherRows = Array.isArray(payload.teacherRows) ? payload.teacherRows : [];

  const ss = SpreadsheetApp.openById(sheetId);
  const suffix = excludeNonChurn ? ' (True Churn)' : ' (All)';
  let summaryName = ('Summary - ' + period + suffix).substring(0, 95);
  let sheet = ss.getSheetByName(summaryName);
  if (!sheet) {
    sheet = ss.insertSheet(summaryName);
  } else {
    sheet.clear();
  }

  let r = 1;
  sheet.getRange(r, 1).setValue('Drop Reason Investigation Summary — ' + period + suffix).setFontSize(14).setFontWeight('bold');
  r++;
  sheet.getRange(r, 1).setValue('Source Tab: ' + tabName + ' | Generated: ' + Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Hong_Kong', 'yyyy-MM-dd HH:mm')).setFontColor('#6B7280');
  r += 2;

  // Table 1: Drop Reason Breakdown
  sheet.getRange(r, 1).setValue('1. Drop Reason Breakdown').setFontWeight('bold').setFontSize(12);
  r++;
  const catHeaders = ['Macro Area', 'Category', 'Drop Count', '% of Drops', 'Lost Hours'];
  sheet.getRange(r, 1, 1, catHeaders.length).setValues([catHeaders]).setFontWeight('bold').setBackground('#A60B2B').setFontColor('#FFFFFF');
  r++;

  if (categoryRows.length > 0) {
    const outCat = categoryRows.map((c) => [c.macroArea, c.category, c.count, c.pct / 100, c.hours]);
    sheet.getRange(r, 1, outCat.length, 5).setValues(outCat);
    sheet.getRange(r, 4, outCat.length, 1).setNumberFormat('0.0%');
    sheet.getRange(r, 5, outCat.length, 1).setNumberFormat('0.0');
    r += outCat.length + 2;
  }

  // Table 2: Teacher Impact Breakdown
  sheet.getRange(r, 1).setValue('2. Teacher Impact Breakdown').setFontWeight('bold').setFontSize(12);
  r++;
  const tHeaders = ['Teacher', 'Total Drops', 'Controllable Drops', 'Lost Hours', 'Missing Acad. Remarks'];
  sheet.getRange(r, 1, 1, tHeaders.length).setValues([tHeaders]).setFontWeight('bold').setBackground('#18181B').setFontColor('#FFFFFF');
  r++;

  if (teacherRows.length > 0) {
    const outT = teacherRows.map((t) => [t.teacher, t.total, t.controllable, t.hours, t.missingAcad]);
    sheet.getRange(r, 1, outT.length, 5).setValues(outT);
    sheet.getRange(r, 4, outT.length, 1).setNumberFormat('0.0');
  }

  sheet.autoResizeColumns(1, 5);

  return {
    ok: true,
    sheetName: summaryName,
    url: ss.getUrl()
  };
}
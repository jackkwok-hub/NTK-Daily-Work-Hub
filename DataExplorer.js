/**
 * NTK Daily Work Hub - Tab 09: Data Explorer & Analytics
 * Runs on-demand keyword searches, cross-year cohort re-enrollment analysis,
 * and dynamic spending/sales breakdowns directly on KLN Student Base.
 *
 * Spending Accuracy:
 *   In KLN Student Base, every row in a YYYY-MM tab is a single lesson carrying
 *   that lesson's own Paid amount. We SUM Paid across EVERY lesson row and
 *   aggregate per (Month, Student ID, Bill Name, Teacher, System, Subject, Level,
 *   Type, School, Grade, Boarding, Reward Name, Handled By) so payloads stay
 *   compact while totals match raw SUM(Paid) to the exact dollar and every
 *   teacher's revenue is attributed individually.
 */

const DEFAULT_EXPLORER_SB_ID = '140OLf100WWx6FwapY0V64RnECkipn3gbhLjDBraG9kA';

function getExplorerStudentBaseId_() {
  const props = PropertiesService.getUserProperties();
  const saved = String(props.getProperty('STUDENT_BASE_ID') || '').trim();
  return saved || DEFAULT_EXPLORER_SB_ID;
}

function parseExplorerMoney_(val) {
  if (typeof val === 'number') return isNaN(val) ? 0 : val;
  const cleaned = String(val || '').replace(/[^0-9.-]/g, '').trim();
  if (!cleaned) return 0;
  const n = parseFloat(cleaned);
  return isNaN(n) ? 0 : n;
}

function extractExplorerYm_(val) {
  const s = String(val || '').trim();
  const m = s.match(/^(\d{4}-\d{2})/);
  return m ? m[1] : '';
}

function getExplorerTargets() {
  const props = PropertiesService.getUserProperties();
  const raw = props.getProperty('EXP_EXEC_TARGETS');
  let targets = { growthPct: 8, schoolTargets: {}, coTargets: {}, mgmtTargets: {} };
  if (raw) {
    try {
      const parsed = JSON.parse(raw);
      targets = Object.assign(targets, parsed);
    } catch (e) {}
  }
  return { ok: true, targets: targets };
}

function saveExplorerTargets(payload) {
  const props = PropertiesService.getUserProperties();
  const clean = {
    growthPct: Number((payload && payload.growthPct) !== undefined ? payload.growthPct : 8),
    schoolTargets: (payload && payload.schoolTargets) || {},
    coTargets: (payload && payload.coTargets) || {},
    mgmtTargets: (payload && payload.mgmtTargets) || {}
  };
  props.setProperty('EXP_EXEC_TARGETS', JSON.stringify(clean));
  return { ok: true, targets: clean, message: 'Executive Report targets saved.' };
}

function normalizeExplorerBoarding_(val) {
  const s = String(val || '').trim().toLowerCase();
  if (!s) return 'No';
  if (s === 'yes' || s === 'true' || s === 'y' || s === '1' || s.includes('board')) return 'Yes';
  return 'No';
}

/**
 * Lists all YYYY-MM tabs in KLN Student Base sorted newest-first.
 */
function getExplorerMonths() {
  const sheetId = getExplorerStudentBaseId_();
  const ss = SpreadsheetApp.openById(sheetId);
  const monthRegex = /^\d{4}-\d{2}$/;
  const months = ss.getSheets()
    .map((s) => s.getName())
    .filter((name) => monthRegex.test(name))
    .sort()
    .reverse();

  return {
    ok: true,
    sheetId: sheetId,
    sheetName: ss.getName(),
    sheetUrl: ss.getUrl(),
    months: months
  };
}

/**
 * Loads ONLY the requested YYYY-MM tab(s) on demand, reads by header name,
 * and compresses session rows into deduplicated student-bill records so
 * Paid & Outstanding are never double-counted across multi-session rows.
 */
function loadExplorerMonthData(monthsList) {
  const reqMonths = Array.isArray(monthsList)
    ? monthsList.map((m) => String(m || '').trim()).filter((m) => /^\d{4}-\d{2}$/.test(m))
    : [];
  if (reqMonths.length === 0) {
    throw new Error('Please select at least one YYYY-MM month to load.');
  }

  const sheetId = getExplorerStudentBaseId_();
  const ss = SpreadsheetApp.openById(sheetId);
  const allRecords = [];
  const loadedMonths = [];
  const missingMonths = [];

  reqMonths.forEach((monthTab) => {
    const sheet = ss.getSheetByName(monthTab);
    if (!sheet) {
      missingMonths.push(monthTab);
      return;
    }

    const raw = sheet.getDataRange().getDisplayValues();
    if (raw.length < 2) {
      loadedMonths.push(monthTab);
      return;
    }

    const headers = raw[0].map((h) => String(h || '').trim().toLowerCase());
    const idx = {
      studentId: headers.indexOf('student id'),
      studentName: headers.indexOf('student name'),
      familyId: headers.indexOf('family id'),
      rewardName: headers.indexOf('reward name'),
      date: headers.indexOf('date'),
      system: headers.indexOf('system'),
      subject: headers.indexOf('subject'),
      level: headers.indexOf('level'),
      type: headers.indexOf('type'),
      billName: headers.indexOf('bill name'),
      teacher: headers.indexOf('teacher'),
      session: headers.indexOf('session'),
      lessonRemarks: headers.indexOf('lesson remarks'),
      hasPaid: headers.indexOf('has paid'),
      paid: headers.indexOf('paid'),
      hasOs: headers.indexOf('has outstanding'),
      outstanding: headers.indexOf('outstanding'),
      school: headers.indexOf('school'),
      boarding: headers.indexOf('boarding'),
      grade: headers.indexOf('student grade'),
      regDate: headers.indexOf('registration date'),
      firstDate: headers.indexOf('first date'),
      handledBy: headers.indexOf('handled by'),
      sibling: headers.indexOf('sibling')
    };

    const getVal = (row, col) => (col > -1 && row[col] !== undefined ? String(row[col]).trim() : '');

    // Aggregate by lesson rows per individual tuple (SUM Paid across EVERY lesson row)
    const tupleMap = {};

    for (let i = 1; i < raw.length; i++) {
      const r = raw[i];
      const sId = getVal(r, idx.studentId);
      const sName = getVal(r, idx.studentName);
      if (!sId && !sName) continue;

      const billName = getVal(r, idx.billName);
      const sysVal = getVal(r, idx.system) || 'Other';
      const subject = getVal(r, idx.subject) || 'Other';
      const lvlVal = getVal(r, idx.level);
      const type = getVal(r, idx.type) || 'Other';
      const remarks = getVal(r, idx.lessonRemarks);
      const teacher = getVal(r, idx.teacher) || '(Unassigned)';
      const school = getVal(r, idx.school) || '(Unknown)';
      const grade = getVal(r, idx.grade) || '(Unknown)';
      const boarding = normalizeExplorerBoarding_(getVal(r, idx.boarding));
      const reward = getVal(r, idx.rewardName) || 'None';
      const handledBy = getVal(r, idx.handledBy) || '(Unassigned)';

      const stuKey = (sId || sName).toLowerCase();
      const displayBill = billName || (subject ? (subject + (type ? ' (' + type + ')' : '')) : '(Unnamed Bill)');
      const courseKey = monthTab + '|' + stuKey + '|' + displayBill.toLowerCase();

      const tupleKey = [
        monthTab, stuKey, displayBill.toLowerCase(), teacher.toLowerCase(),
        sysVal.toLowerCase(), subject.toLowerCase(), lvlVal.toLowerCase(),
        type.toLowerCase(), school.toLowerCase(), grade.toLowerCase(),
        boarding, reward.toLowerCase(), handledBy.toLowerCase()
      ].join('|');

      const paidNum = parseExplorerMoney_(getVal(r, idx.paid));

      if (!tupleMap[tupleKey]) {
        tupleMap[tupleKey] = {
          m: monthTab,
          ck: courseKey,
          sid: sId,
          sn: sName,
          fid: getVal(r, idx.familyId),
          rw: reward,
          sys: sysVal,
          sub: subject,
          lvl: lvlVal,
          tp: type,
          bn: displayBill,
          tc: teacher,
          tcs: [teacher],
          rem: remarks,
          paid: paidNum,
          sch: school,
          brd: boarding,
          grd: grade,
          hb: handledBy,
          sib: getVal(r, idx.sibling),
          regYm: extractExplorerYm_(getVal(r, idx.regDate)),
          fdYm: extractExplorerYm_(getVal(r, idx.firstDate)),
          sess: 1
        };
      } else {
        tupleMap[tupleKey].paid += paidNum;
        tupleMap[tupleKey].sess += 1;
        if (!tupleMap[tupleKey].rem && remarks) tupleMap[tupleKey].rem = remarks;
      }
    }

    Object.keys(tupleMap).forEach((k) => {
      const b = tupleMap[k];
      b.paid = Math.round(b.paid * 100) / 100;
      allRecords.push(b);
    });

    loadedMonths.push(monthTab);
  });

  return {
    ok: true,
    loadedMonths: loadedMonths,
    missingMonths: missingMonths,
    recordCount: allRecords.length,
    records: allRecords
  };
}

/**
 * Exports Data Explorer results to a formatted Google Sheet in Drive (respecting Test Mode).
 */
function exportExplorerToSheet(payload) {
  const titleBase = String(payload.title || 'Data Explorer Export').trim();
  const headers = Array.isArray(payload.headers) ? payload.headers : [];
  const rows = Array.isArray(payload.rows) ? payload.rows : [];
  if (headers.length === 0 || rows.length === 0) {
    throw new Error('No rows to export.');
  }

  const isTestMode = getTestMode_();
  const tz = Session.getScriptTimeZone() || 'Asia/Hong_Kong';
  const dateStamp = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const sheetTitle = (isTestMode ? '[TEST]_' : '') + dateStamp + ' — ' + titleBase;

  const ss = SpreadsheetApp.create(sheetTitle);
  const sh = ss.getSheets()[0];
  sh.setName('Results');

  sh.getRange(1, 1, 1, headers.length)
    .setValues([headers])
    .setFontWeight('bold')
    .setBackground('#A60B2B')
    .setFontColor('#FFFFFF');
  sh.setFrozenRows(1);

  sh.getRange(2, 1, rows.length, headers.length).setValues(rows);

  // Format currency columns automatically
  headers.forEach((h, cIdx) => {
    if (/\(\$\)/.test(String(h || ''))) {
      sh.getRange(2, cIdx + 1, rows.length, 1).setNumberFormat('$#,##0');
    }
  });
  sh.autoResizeColumns(1, headers.length);

  return {
    ok: true,
    isTest: isTestMode,
    name: ss.getName(),
    url: ss.getUrl(),
    message: (isTestMode ? '[TEST MODE] ' : '') + 'Exported ' + rows.length + ' row(s) to Google Sheet.'
  };
}

/**
 * Renders a Data Explorer HTML summary/lead table to vector PDF via Cloud Run Playwright.
 */
function exportExplorerToPdf(payload) {
  const html = String(payload.html || '').trim();
  const footerLeft = String(payload.footerLeft || 'NTK Data Explorer & Analytics').trim();
  const baseName = String(payload.fileName || 'Data_Explorer_Report').trim();
  const isTestMode = getTestMode_();
  const tz = Session.getScriptTimeZone() || 'Asia/Hong_Kong';
  const dateStamp = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const cleanBase = baseName.replace(/[\\/:*?"<>|]+/g, '').replace(/\s+/g, '_');
  const fileName = (isTestMode ? '[TEST]_' : '') + dateStamp + '_' + cleanBase + '.pdf';

  const blob = renderPdfViaCloudRun(html, footerLeft);
  return {
    ok: true,
    isTest: isTestMode,
    fileName: fileName,
    pdfBase64: Utilities.base64Encode(blob.getBytes())
  };
}

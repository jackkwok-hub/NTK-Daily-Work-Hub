/**
 * NTK Daily Work Hub - TimetablePlanner.js
 * Tab 10: Multi-Season Timetable Planner backend persistence.
 *
 * Stores planner configuration and course schedules in a user-configured Google Sheet
 * (ID saved in UserProperties key `TP_PLANNER_SHEET_ID`) across 5 structured tabs:
 *   - TP_Seasons
 *   - TP_Teachers
 *   - TP_Eligibility
 *   - TP_Rules
 *   - TP_Courses
 *
 * CRITICAL TIME HANDLING:
 *   - Always reads via `.getDisplayValues()` so HH:mm time strings and YYYY-MM-DD dates
 *     are never shifted by Apps Script 1899 HKT timezone conversion.
 *   - Always writes plain-text `@` number format BEFORE `.setValues()` on every tab.
 */

const TP_PROP_SHEET_ID = 'TP_PLANNER_SHEET_ID';
const TP_TAB_SEASONS = 'TP_Seasons';
const TP_TAB_TEACHERS = 'TP_Teachers';
const TP_TAB_ELIGIBILITY = 'TP_Eligibility';
const TP_TAB_RULES = 'TP_Rules';
const TP_TAB_COURSES = 'TP_Courses';

const TP_HEADERS = {
  TP_Seasons: [
    'seasonId', 'name', 'mode',
    'defaultPeakStart', 'defaultPeakEnd',
    'defaultNonPeakStart', 'defaultNonPeakEnd',
    'periodsJson', 'isActive'
  ],
  TP_Teachers: [
    'name', 'peakStart', 'peakEnd',
    'nonPeakStart', 'nonPeakEnd', 'peakEndDate',
    'offDays', 'leaveDates', 'lunchB', 'lunchPeak', 'lunchPost'
  ],
  TP_Eligibility: [
    'courseType', 'eligKey', 'teacher', 'status'
  ],
  TP_Rules: [
    'id', 'name', 'type', 'severity', 'active', 'configJson', 'note'
  ],
  TP_Courses: [
    'seasonId', 'id', 'type', 'curriculum', 'subject', 'shortLabel',
    'teacher', 'cadence', 'duration', 'periods',
    'startB', 'startPeak', 'startPost',
    'eligKey', 'examDate', 'examLabel', 'lowPriority', 'lockedTeacher', 'popularity'
  ]
};

/* ==================== TIME & FORMAT HELPERS ==================== */

/**
 * Converts a numeric hour (e.g. 12.5) or "HH:mm" string into normalized "HH:mm" plain text.
 * Returns '' if empty/null/NaN.
 */
function tpFormatHourText_(val) {
  if (val === null || val === undefined || val === '') return '';
  if (typeof val === 'number' && !isNaN(val)) {
    const totalMins = Math.round(val * 60);
    const h = Math.floor(totalMins / 60);
    const m = totalMins % 60;
    return String(h).padStart(2, '0') + ':' + String(m).padStart(2, '0');
  }
  const s = String(val).trim();
  if (!s) return '';
  const mHm = s.match(/^(\d{1,2}):(\d{2})(?::\d{2})?$/);
  if (mHm) {
    return String(Number(mHm[1])).padStart(2, '0') + ':' + mHm[2];
  }
  const num = Number(s);
  if (!isNaN(num)) return tpFormatHourText_(num);
  return s;
}

/**
 * Parses "HH:mm" plain text or numeric string into numeric hours (e.g. "12:30" -> 12.5).
 * Returns null if blank or invalid.
 */
function tpParseHourNum_(val) {
  if (val === null || val === undefined || val === '') return null;
  if (typeof val === 'number') return isNaN(val) ? null : val;
  const s = String(val).trim();
  if (!s) return null;
  const mHm = s.match(/^(\d{1,2}):(\d{2})(?::\d{2})?$/);
  if (mHm) {
    return Number(mHm[1]) + (Number(mHm[2]) / 60);
  }
  const num = Number(s);
  return isNaN(num) ? null : num;
}

function tpSafeJsonParse_(str, fallback) {
  const s = String(str || '').trim();
  if (!s) return fallback;
  try {
    return JSON.parse(s);
  } catch (e) {
    return fallback;
  }
}

function tpNormalizeBool_(val, defaultVal) {
  if (val === true || val === false) return val;
  const s = String(val === null || val === undefined ? '' : val).trim().toLowerCase();
  if (s === 'true' || s === '1' || s === 'yes') return true;
  if (s === 'false' || s === '0' || s === 'no') return false;
  return Boolean(defaultVal);
}

/* ==================== SHEET SETUP & LOW-LEVEL I/O ==================== */

function tpEnsurePlannerTabs_(ss) {
  const tabOrder = [
    TP_TAB_SEASONS,
    TP_TAB_TEACHERS,
    TP_TAB_ELIGIBILITY,
    TP_TAB_RULES,
    TP_TAB_COURSES
  ];

  tabOrder.forEach((tabName) => {
    const headers = TP_HEADERS[tabName];
    let sh = ss.getSheetByName(tabName);
    if (!sh) {
      sh = ss.insertSheet(tabName);
    }
    const lastRow = sh.getLastRow();
    const lastCol = sh.getLastColumn();
    if (lastRow === 0 || lastCol === 0) {
      const hdrRange = sh.getRange(1, 1, 1, headers.length);
      hdrRange.setNumberFormat('@');
      hdrRange.setValues([headers]);
      hdrRange.setBackground('#A60B2B')
        .setFontColor('#FFFFFF')
        .setFontWeight('bold');
      sh.setFrozenRows(1);
    }
  });
}

function tpWriteTabRows_(ss, tabName, headers, rows) {
  let sh = ss.getSheetByName(tabName);
  if (!sh) sh = ss.insertSheet(tabName);

  const totalRows = 1 + rows.length;
  const totalCols = headers.length;

  sh.clearContents();

  // Ensure grid capacity without leaving stale rows
  const maxRows = sh.getMaxRows();
  if (maxRows < totalRows) {
    sh.insertRowsAfter(maxRows, totalRows - maxRows);
  }
  const maxCols = sh.getMaxColumns();
  if (maxCols < totalCols) {
    sh.insertColumnsAfter(maxCols, totalCols - maxCols);
  }

  const allRows = [headers].concat(rows.map((r) => {
    const out = [];
    for (let c = 0; c < totalCols; c++) {
      const v = r[c];
      out.push(v === null || v === undefined ? '' : String(v));
    }
    return out;
  }));

  const fullRange = sh.getRange(1, 1, allRows.length, totalCols);
  // CRITICAL: Format as plain text '@' BEFORE writing so HH:mm & YYYY-MM-DD never shift
  fullRange.setNumberFormat('@');
  fullRange.setValues(allRows);

  sh.getRange(1, 1, 1, totalCols)
    .setBackground('#A60B2B')
    .setFontColor('#FFFFFF')
    .setFontWeight('bold');
  sh.setFrozenRows(1);
}

function tpReadTabObjects_(ss, tabName) {
  const sh = ss.getSheetByName(tabName);
  if (!sh) return [];
  const lastRow = sh.getLastRow();
  const lastCol = sh.getLastColumn();
  if (lastRow < 2 || lastCol < 1) return [];

  // CRITICAL: Use getDisplayValues() to prevent 1899 HKT timezone shift on HH:mm times
  const values = sh.getRange(1, 1, lastRow, lastCol).getDisplayValues();
  const headers = values[0].map((h) => String(h || '').trim());
  const out = [];

  for (let r = 1; r < values.length; r++) {
    const row = values[r];
    let hasAny = false;
    const obj = {};
    for (let c = 0; c < headers.length; c++) {
      const key = headers[c];
      if (!key) continue;
      const cell = String(row[c] === undefined ? '' : row[c]).trim();
      if (cell !== '') hasAny = true;
      obj[key] = cell;
    }
    if (hasAny) out.push(obj);
  }
  return out;
}

function tpGetSavedSheetId_() {
  return String(PropertiesService.getUserProperties().getProperty(TP_PROP_SHEET_ID) || '').trim();
}

function tpOpenPlannerSheet_(sheetIdOverride) {
  const sheetId = String(sheetIdOverride || tpGetSavedSheetId_() || '').trim();
  if (!sheetId) {
    throw new Error('No Timetable Planner Sheet connected yet. Connect or create one in Settings.');
  }
  try {
    return SpreadsheetApp.openById(sheetId);
  } catch (err) {
    throw new Error('Unable to open Planner Sheet (' + sheetId + '): ' + (err.message || err));
  }
}

/* ==================== PUBLIC API ==================== */

function getTimetablePlannerConfig() {
  const sheetId = tpGetSavedSheetId_();
  let sheetUrl = '';
  let sheetName = '';
  let connected = false;

  if (sheetId) {
    try {
      const ss = SpreadsheetApp.openById(sheetId);
      sheetUrl = ss.getUrl();
      sheetName = ss.getName();
      connected = true;
    } catch (e) {
      connected = false;
    }
  }

  return {
    ok: true,
    connected: connected,
    sheetId: sheetId,
    sheetUrl: sheetUrl,
    sheetName: sheetName,
    isTestMode: typeof getTestMode_ === 'function' ? getTestMode_() : false
  };
}

function connectTimetablePlannerSheet(urlOrId) {
  const sheetId = extractSheetId_(urlOrId);
  const ss = tpOpenPlannerSheet_(sheetId);
  tpEnsurePlannerTabs_(ss);
  PropertiesService.getUserProperties().setProperty(TP_PROP_SHEET_ID, sheetId);

  const data = tpReadPlannerDataFromSheet_(ss);
  return {
    ok: true,
    connected: true,
    sheetId: sheetId,
    sheetUrl: ss.getUrl(),
    sheetName: ss.getName(),
    data: data,
    message: 'Connected Planner Sheet: ' + ss.getName()
  };
}

function createTimetablePlannerSheet(titleOverride) {
  const isTest = typeof getTestMode_ === 'function' ? getTestMode_() : false;
  const baseTitle = String(titleOverride || '').trim() || 'NTK Timetable Planner DB';
  const finalTitle = isTest && baseTitle.indexOf('[TEST]') !== 0
    ? ('[TEST] ' + baseTitle)
    : baseTitle;

  const ss = SpreadsheetApp.create(finalTitle);
  tpEnsurePlannerTabs_(ss);

  // Remove default empty Sheet1 if still present
  const defaultSh = ss.getSheetByName('Sheet1');
  if (defaultSh && ss.getSheets().length > 1) {
    ss.deleteSheet(defaultSh);
  }

  const sheetId = ss.getId();
  PropertiesService.getUserProperties().setProperty(TP_PROP_SHEET_ID, sheetId);

  return {
    ok: true,
    connected: true,
    isTest: isTest,
    sheetId: sheetId,
    sheetUrl: ss.getUrl(),
    sheetName: ss.getName(),
    data: tpReadPlannerDataFromSheet_(ss),
    message: 'Created & connected Planner Sheet: ' + ss.getName()
  };
}

function disconnectTimetablePlannerSheet() {
  PropertiesService.getUserProperties().deleteProperty(TP_PROP_SHEET_ID);
  return { ok: true, message: 'Disconnected Planner Sheet.' };
}

function loadTimetablePlannerData() {
  const sheetId = tpGetSavedSheetId_();
  if (!sheetId) {
    return {
      ok: true,
      connected: false,
      sheetId: '',
      sheetUrl: '',
      sheetName: '',
      data: null
    };
  }
  const ss = tpOpenPlannerSheet_(sheetId);
  tpEnsurePlannerTabs_(ss);
  const data = tpReadPlannerDataFromSheet_(ss);
  return {
    ok: true,
    connected: true,
    sheetId: sheetId,
    sheetUrl: ss.getUrl(),
    sheetName: ss.getName(),
    data: data
  };
}

function tpReadPlannerDataFromSheet_(ss) {
  const seasonRows = tpReadTabObjects_(ss, TP_TAB_SEASONS);
  const teacherRows = tpReadTabObjects_(ss, TP_TAB_TEACHERS);
  const eligRows = tpReadTabObjects_(ss, TP_TAB_ELIGIBILITY);
  const ruleRows = tpReadTabObjects_(ss, TP_TAB_RULES);
  const courseRows = tpReadTabObjects_(ss, TP_TAB_COURSES);

  let activeSeasonId = '';
  const seasons = seasonRows.map((r) => {
    const id = r.seasonId || ('season_' + Math.random().toString(36).slice(2, 8));
    if (tpNormalizeBool_(r.isActive, false) && !activeSeasonId) {
      activeSeasonId = id;
    }
    const periods = tpSafeJsonParse_(r.periodsJson, []);
    return {
      id: id,
      name: r.name || id,
      mode: r.mode === 'intensive_only' ? 'intensive_only' : 'intensive_and_drilling',
      defaultPeakStart: tpFormatHourText_(r.defaultPeakStart) || '11:00',
      defaultPeakEnd: tpFormatHourText_(r.defaultPeakEnd) || '20:00',
      defaultNonPeakStart: tpFormatHourText_(r.defaultNonPeakStart) || '13:00',
      defaultNonPeakEnd: tpFormatHourText_(r.defaultNonPeakEnd) || '20:00',
      periods: Array.isArray(periods) ? periods : []
    };
  });
  if (!activeSeasonId && seasons.length > 0) activeSeasonId = seasons[0].id;

  const teachers = teacherRows.map((r) => {
    const offDays = r.offDays
      ? r.offDays.split(',').map((s) => s.trim()).filter(Boolean)
      : [];
    const leaveDates = r.leaveDates
      ? r.leaveDates.split(',').map((s) => s.trim()).filter(Boolean)
      : [];
    return {
      name: r.name,
      peakStart: tpFormatHourText_(r.peakStart) || '11:00',
      peakEnd: tpFormatHourText_(r.peakEnd) || '20:00',
      nonPeakStart: tpFormatHourText_(r.nonPeakStart) || '13:00',
      nonPeakEnd: tpFormatHourText_(r.nonPeakEnd) || '20:00',
      peakEndDate: r.peakEndDate || '',
      offDays: offDays,
      leaveDates: leaveDates,
      lunchB: tpParseHourNum_(r.lunchB),
      lunchPeak: tpParseHourNum_(r.lunchPeak),
      lunchPost: tpParseHourNum_(r.lunchPost)
    };
  }).filter((t) => Boolean(t.name));

  const eligibility = { int: {}, drl: {} };
  eligRows.forEach((r) => {
    const ct = r.courseType === 'drl' ? 'drl' : 'int';
    const key = r.eligKey;
    if (!key) return;
    if (!eligibility[ct][key]) eligibility[ct][key] = {};
    if (r.teacher && r.teacher !== '_SUBJECT_ONLY_' && (r.status === 'Can Teach' || r.status === 'Prefer Not')) {
      eligibility[ct][key][r.teacher] = r.status;
    }
  });

  const rules = ruleRows.map((r) => ({
    id: r.id || ('rule_' + Math.random().toString(36).slice(2, 8)),
    name: r.name || 'Unnamed Rule',
    type: r.type || 'custom_note',
    severity: (r.severity === 'error' || r.severity === 'warn' || r.severity === 'info') ? r.severity : 'info',
    active: tpNormalizeBool_(r.active, true),
    config: tpSafeJsonParse_(r.configJson, {}),
    note: r.note || ''
  }));

  const coursesBySeason = {};
  seasons.forEach((s) => { coursesBySeason[s.id] = []; });

  courseRows.forEach((r) => {
    const sid = r.seasonId || activeSeasonId || 'default';
    if (!coursesBySeason[sid]) coursesBySeason[sid] = [];
    const periods = r.periods
      ? r.periods.split(',').map((s) => s.trim()).filter(Boolean)
      : [];
    const durationNum = Number(r.duration);
    const startB = tpParseHourNum_(r.startB);
    const startPeak = tpParseHourNum_(r.startPeak);
    const startPost = tpParseHourNum_(r.startPost);

    const courseObj = {
      id: r.id || ('c_' + Math.random().toString(36).slice(2, 8)),
      type: r.type || 'int',
      curriculum: r.curriculum || '',
      subject: r.subject || '',
      shortLabel: r.shortLabel || r.subject || '',
      teacher: r.teacher || '',
      cadence: r.cadence || (r.type === 'lunch' ? 'LUNCH' : 'INT'),
      duration: !isNaN(durationNum) && durationNum > 0 ? durationNum : 1.0,
      periods: periods,
      startPeak: startPeak !== null ? startPeak : 11.0,
      startPost: startPost !== null ? startPost : (startPeak !== null ? startPeak : 13.0),
      eligKey: r.eligKey || null,
      examDate: r.examDate || null,
      examLabel: r.examLabel || null,
      lowPriority: tpNormalizeBool_(r.lowPriority, false),
      lockedTeacher: r.lockedTeacher || null,
      popularity: r.popularity || (r.type === 'lunch' ? '' : (tpNormalizeBool_(r.lowPriority, false) ? 'Low' : 'Mid'))
    };
    if (startB !== null) {
      courseObj.startB = startB;
    }
    coursesBySeason[sid].push(courseObj);
  });

  const hasData = seasons.length > 0 || teachers.length > 0 || rules.length > 0 || courseRows.length > 0;
  return {
    schemaVersion: '1.0',
    hasData: hasData,
    activeSeasonId: activeSeasonId,
    seasons: seasons,
    teachers: teachers,
    eligibility: eligibility,
    rules: rules,
    coursesBySeason: coursesBySeason
  };
}

function saveTimetablePlannerData(data) {
  if (!data || typeof data !== 'object') {
    throw new Error('Invalid timetable planner payload.');
  }
  const ss = tpOpenPlannerSheet_();
  tpEnsurePlannerTabs_(ss);

  const activeSeasonId = String(data.activeSeasonId || '');
  const seasons = Array.isArray(data.seasons) ? data.seasons : [];
  const teachers = Array.isArray(data.teachers) ? data.teachers : [];
  const eligibility = (data.eligibility && typeof data.eligibility === 'object') ? data.eligibility : { int: {}, drl: {} };
  const rules = Array.isArray(data.rules) ? data.rules : [];
  const coursesBySeason = (data.coursesBySeason && typeof data.coursesBySeason === 'object') ? data.coursesBySeason : {};

  // 1. TP_Seasons
  const seasonRows = seasons.map((s) => [
    s.id || '',
    s.name || '',
    s.mode === 'intensive_only' ? 'intensive_only' : 'intensive_and_drilling',
    tpFormatHourText_(s.defaultPeakStart) || '11:00',
    tpFormatHourText_(s.defaultPeakEnd) || '20:00',
    tpFormatHourText_(s.defaultNonPeakStart) || '13:00',
    tpFormatHourText_(s.defaultNonPeakEnd) || '20:00',
    JSON.stringify(Array.isArray(s.periods) ? s.periods : []),
    (s.id && s.id === activeSeasonId) ? 'true' : 'false'
  ]);
  tpWriteTabRows_(ss, TP_TAB_SEASONS, TP_HEADERS.TP_Seasons, seasonRows);

  // 2. TP_Teachers
  const teacherRows = teachers.map((t) => [
    t.name || '',
    tpFormatHourText_(t.peakStart) || '11:00',
    tpFormatHourText_(t.peakEnd) || '20:00',
    tpFormatHourText_(t.nonPeakStart) || '13:00',
    tpFormatHourText_(t.nonPeakEnd) || '20:00',
    String(t.peakEndDate || ''),
    Array.isArray(t.offDays) ? t.offDays.join(', ') : String(t.offDays || ''),
    Array.isArray(t.leaveDates) ? t.leaveDates.join(', ') : String(t.leaveDates || ''),
    tpFormatHourText_(t.lunchB),
    tpFormatHourText_(t.lunchPeak),
    tpFormatHourText_(t.lunchPost)
  ]);
  tpWriteTabRows_(ss, TP_TAB_TEACHERS, TP_HEADERS.TP_Teachers, teacherRows);

  // 3. TP_Eligibility
  const eligRows = [];
  ['int', 'drl'].forEach((ct) => {
    const map = eligibility[ct] || {};
    Object.keys(map).sort().forEach((eligKey) => {
      const tMap = map[eligKey] || {};
      const tNames = Object.keys(tMap).filter((tn) => tMap[tn] === 'Can Teach' || tMap[tn] === 'Prefer Not');
      if (tNames.length === 0) {
        eligRows.push([ct, eligKey, '_SUBJECT_ONLY_', '']);
      } else {
        tNames.sort().forEach((tn) => {
          eligRows.push([ct, eligKey, tn, tMap[tn]]);
        });
      }
    });
  });
  tpWriteTabRows_(ss, TP_TAB_ELIGIBILITY, TP_HEADERS.TP_Eligibility, eligRows);

  // 4. TP_Rules
  const ruleRows = rules.map((r) => [
    r.id || '',
    r.name || '',
    r.type || 'custom_note',
    r.severity || 'info',
    r.active === false ? 'false' : 'true',
    JSON.stringify(r.config || {}),
    r.note || ''
  ]);
  tpWriteTabRows_(ss, TP_TAB_RULES, TP_HEADERS.TP_Rules, ruleRows);

  // 5. TP_Courses
  const courseRows = [];
  Object.keys(coursesBySeason).forEach((sid) => {
    const list = Array.isArray(coursesBySeason[sid]) ? coursesBySeason[sid] : [];
    list.forEach((c) => {
      courseRows.push([
        sid,
        c.id || '',
        c.type || 'int',
        c.curriculum || '',
        c.subject || '',
        c.shortLabel || '',
        c.teacher || '',
        c.cadence || 'INT',
        c.duration !== undefined && c.duration !== null ? String(c.duration) : '1',
        Array.isArray(c.periods) ? c.periods.join(',') : String(c.periods || ''),
        c.startB !== undefined && c.startB !== null ? tpFormatHourText_(c.startB) : '',
        tpFormatHourText_(c.startPeak),
        tpFormatHourText_(c.startPost),
        c.eligKey || '',
        c.examDate || '',
        c.examLabel || '',
        c.lowPriority ? 'true' : 'false',
        c.lockedTeacher || '',
        c.popularity || ''
      ]);
    });
  });
  tpWriteTabRows_(ss, TP_TAB_COURSES, TP_HEADERS.TP_Courses, courseRows);

  const nowStr = Utilities.formatDate(new Date(), 'Asia/Hong_Kong', 'yyyy-MM-dd HH:mm:ss');
  return {
    ok: true,
    savedAt: nowStr,
    sheetUrl: ss.getUrl(),
    sheetName: ss.getName(),
    counts: {
      seasons: seasonRows.length,
      teachers: teacherRows.length,
      eligibility: eligRows.length,
      rules: ruleRows.length,
      courses: courseRows.length
    },
    message: 'Saved Timetable Planner to "' + ss.getName() + '" (' + courseRows.length + ' courses).'
  };
}

/* ==================== OUTPUT TIMETABLES SHEET EXPORT (PHASE 2) ==================== */

const TP_TAB_OUT_INTENSIVE = 'Output_Intensive';
const TP_TAB_OUT_DRILLING = 'Output_Drilling';

/**
 * Duplicates an existing output tab as a timestamped backup before clearing it for overwrite.
 * Returns { sheet, backupName }.
 */
function tpBackupAndPrepareOutputTab_(ss, tabName, stamp) {
  let sh = ss.getSheetByName(tabName);
  let backupName = '';

  if (sh) {
    if (sh.getLastRow() > 0) {
      let candidate = tabName + '_Backup_' + stamp;
      if (ss.getSheetByName(candidate)) {
        candidate = tabName + '_Backup_' + stamp + '_' + Utilities.formatDate(new Date(), 'Asia/Hong_Kong', 'ss');
      }
      const copy = sh.copyTo(ss);
      copy.setName(candidate);
      backupName = candidate;
    }
    sh.clear();
  } else {
    sh = ss.insertSheet(tabName);
  }
  return { sheet: sh, backupName: backupName };
}

function tpCanonicalIntensiveGroup_(curriculum) {
  const s = String(curriculum || '').trim();
  const low = s.toLowerCase();
  if (low.indexOf('junior') > -1 || /^g\d/.test(low)) return 'Junior Academy';
  if (low.indexOf('gce as') > -1) return 'GCE AS';
  if (low.indexOf('gce a2') > -1) return 'GCE A2';
  if (low.indexOf('ibdp') > -1) return 'IBDP';
  if (low.indexOf('igcse') > -1) return 'IGCSE';
  return s || 'Other';
}

function tpCanonicalDrillingGroup_(curriculum) {
  const s = String(curriculum || '').trim();
  const low = s.toLowerCase();
  if (low.indexOf('ibdp') > -1) return 'IBDP';
  if (low.indexOf('cie') > -1) return 'IGCSE CIE';
  if (low.indexOf('edexcel') > -1) return 'IGCSE Edexcel';
  return s || 'Other';
}

function tpWriteOutputIntensiveTab_(ss, seasonName, courses, stamp, nowDisplay) {
  const prep = tpBackupAndPrepareOutputTab_(ss, TP_TAB_OUT_INTENSIVE, stamp);
  const sh = prep.sheet;

  const baseGroups = ['Junior Academy', 'GCE AS', 'GCE A2', 'IBDP', 'IGCSE'];
  const extraGroups = [];
  courses.forEach((c) => {
    const g = tpCanonicalIntensiveGroup_(c.curriculum);
    if (baseGroups.indexOf(g) === -1 && extraGroups.indexOf(g) === -1) extraGroups.push(g);
  });
  const colGroups = baseGroups.concat(extraGroups);
  const matrixCols = 1 + colGroups.length;

  // Build unique sorted time slots
  const slotMap = {};
  courses.forEach((c) => {
    const st = tpParseHourNum_(c.startPeak);
    const sNum = st !== null ? st : 11.0;
    const dur = Number(c.duration) > 0 ? Number(c.duration) : 1.5;
    const eNum = sNum + dur;
    const label = tpFormatHourText_(sNum) + '–' + tpFormatHourText_(eNum);
    if (!slotMap[label]) slotMap[label] = { label: label, start: sNum, end: eNum, byGroup: {} };
    const grp = tpCanonicalIntensiveGroup_(c.curriculum);
    if (!slotMap[label].byGroup[grp]) slotMap[label].byGroup[grp] = [];
    slotMap[label].byGroup[grp].push(c);
  });

  const slots = Object.keys(slotMap).map((k) => slotMap[k]).sort((a, b) => (a.start - b.start) || (a.end - b.end));

  // Build sheet rows
  const totalWidth = Math.max(matrixCols, 8);
  const padRow = (arr) => {
    const out = arr.slice();
    while (out.length < totalWidth) out.push('');
    return out;
  };

  const rows = [];
  rows.push(padRow(['NTK INTENSIVE TIMETABLE — ' + seasonName + ' (Exported ' + nowDisplay + ' HKT)']));
  rows.push(padRow(['1. Curriculum × Time Slot Grid']));
  const matrixHdrRowIdx = rows.length + 1;
  rows.push(padRow(['Time Slot'].concat(colGroups)));

  const matrixStartRow = rows.length + 1;
  if (slots.length === 0) {
    rows.push(padRow(['(No intensive courses in this season)']));
  } else {
    slots.forEach((sl) => {
      const r = [sl.label];
      colGroups.forEach((g) => {
        const list = sl.byGroup[g] || [];
        const txt = list.map((c) => {
          const pop = c.popularity ? (' [' + c.popularity + ']') : '';
          return (c.shortLabel || c.subject || '') + pop + '\n' + (c.teacher || 'TBA');
        }).join('\n---\n');
        r.push(txt);
      });
      rows.push(padRow(r));
    });
  }
  const matrixEndRow = rows.length;

  rows.push(padRow([]));
  rows.push(padRow(['2. Full Intensive Course List (' + courses.length + ' courses)']));
  const listHdrRowIdx = rows.length + 1;
  rows.push(padRow(['Curriculum Group', 'Curriculum', 'Course / Subject', 'Short Label', 'Teacher', 'Start Time', 'End Time', 'Popularity']));

  const sortedFlat = courses.slice().sort((a, b) => {
    const ga = colGroups.indexOf(tpCanonicalIntensiveGroup_(a.curriculum));
    const gb = colGroups.indexOf(tpCanonicalIntensiveGroup_(b.curriculum));
    if (ga !== gb) return ga - gb;
    const sa = tpParseHourNum_(a.startPeak) || 0;
    const sb = tpParseHourNum_(b.startPeak) || 0;
    return (sa - sb) || String(a.shortLabel || '').localeCompare(String(b.shortLabel || ''));
  });

  sortedFlat.forEach((c) => {
    const sNum = tpParseHourNum_(c.startPeak);
    const st = sNum !== null ? sNum : 11.0;
    const dur = Number(c.duration) > 0 ? Number(c.duration) : 1.5;
    rows.push(padRow([
      tpCanonicalIntensiveGroup_(c.curriculum),
      c.curriculum || '',
      c.subject || '',
      c.shortLabel || '',
      c.teacher || '',
      tpFormatHourText_(st),
      tpFormatHourText_(st + dur),
      c.popularity || ''
    ]));
  });

  // Ensure sheet capacity & write as plain text '@' first
  if (sh.getMaxRows() < rows.length) sh.insertRowsAfter(sh.getMaxRows(), rows.length - sh.getMaxRows());
  if (sh.getMaxColumns() < totalWidth) sh.insertColumnsAfter(sh.getMaxColumns(), totalWidth - sh.getMaxColumns());

  const fullRange = sh.getRange(1, 1, rows.length, totalWidth);
  fullRange.setNumberFormat('@');
  fullRange.setValues(rows);
  fullRange.setVerticalAlignment('top').setWrap(true).setFontFamily('Arial').setFontSize(10);

  // Styling
  sh.getRange(1, 1, 1, totalWidth).merge()
    .setBackground('#A60B2B').setFontColor('#FFFFFF').setFontWeight('bold').setFontSize(12).setVerticalAlignment('middle');
  sh.setRowHeight(1, 32);

  sh.getRange(2, 1, 1, totalWidth).merge().setFontWeight('bold').setFontColor('#A60B2B').setBackground('#FDF2F4');
  sh.getRange(matrixHdrRowIdx, 1, 1, matrixCols)
    .setBackground('#18181B').setFontColor('#FFFFFF').setFontWeight('bold').setHorizontalAlignment('center');

  if (matrixEndRow >= matrixStartRow) {
    const mRange = sh.getRange(matrixStartRow, 1, matrixEndRow - matrixStartRow + 1, matrixCols);
    mRange.setBorder(true, true, true, true, true, true, '#D1D5DB', SpreadsheetApp.BorderStyle.SOLID);
    sh.getRange(matrixStartRow, 1, matrixEndRow - matrixStartRow + 1, 1).setFontWeight('bold').setBackground('#F9FAFB');
  }

  sh.getRange(listHdrRowIdx - 1, 1, 1, totalWidth).merge().setFontWeight('bold').setFontColor('#A60B2B').setBackground('#FDF2F4');
  sh.getRange(listHdrRowIdx, 1, 1, 8).setBackground('#18181B').setFontColor('#FFFFFF').setFontWeight('bold');
  if (rows.length > listHdrRowIdx) {
    sh.getRange(listHdrRowIdx + 1, 1, rows.length - listHdrRowIdx, 8)
      .setBorder(true, true, true, true, true, true, '#E5E7EB', SpreadsheetApp.BorderStyle.SOLID);
  }

  sh.setColumnWidth(1, 130);
  for (let c = 2; c <= totalWidth; c++) sh.setColumnWidth(c, 195);
  sh.setFrozenRows(matrixHdrRowIdx);

  return { tabName: TP_TAB_OUT_INTENSIVE, backupName: prep.backupName, count: courses.length };
}

function tpWriteOutputDrillingTab_(ss, seasonName, courses, stamp, nowDisplay) {
  const prep = tpBackupAndPrepareOutputTab_(ss, TP_TAB_OUT_DRILLING, stamp);
  const sh = prep.sheet;

  const baseGroups = ['IBDP', 'IGCSE CIE', 'IGCSE Edexcel'];
  const extraGroups = [];
  courses.forEach((c) => {
    const g = tpCanonicalDrillingGroup_(c.curriculum);
    if (baseGroups.indexOf(g) === -1 && extraGroups.indexOf(g) === -1) extraGroups.push(g);
  });
  const groups = baseGroups.concat(extraGroups);

  const totalWidth = 10;
  const padRow = (arr) => {
    const out = arr.slice();
    while (out.length < totalWidth) out.push('');
    return out;
  };

  const rows = [];
  const sectionRows = [];
  const hdrRows = [];

  rows.push(padRow(['NTK DRILLING TIMETABLE — ' + seasonName + ' (Exported ' + nowDisplay + ' HKT)']));

  groups.forEach((grp) => {
    const list = courses.filter((c) => tpCanonicalDrillingGroup_(c.curriculum) === grp).sort((a, b) => {
      const ca = String(a.cadence || '');
      const cb = String(b.cadence || '');
      if (ca !== cb) return ca === 'MWF' ? -1 : 1;
      const sa = tpParseHourNum_(a.startPeak) || 0;
      const sb = tpParseHourNum_(b.startPeak) || 0;
      return (sa - sb) || String(a.shortLabel || '').localeCompare(String(b.shortLabel || ''));
    });

    rows.push(padRow([]));
    sectionRows.push(rows.length + 1);
    rows.push(padRow([grp + ' DRILLING (' + list.length + ' courses — Mon–Fri only; No Sat/Sun Drilling)']));

    hdrRows.push(rows.length + 1);
    rows.push(padRow(['Cadence', 'Curriculum', 'Subject', 'Short Label', 'Teacher', 'Peak Time', 'Post-Peak Time', 'Popularity', 'Official Exam Date', 'Exam Details']));

    if (list.length === 0) {
      rows.push(padRow(['', '', '(No drilling courses in this curriculum)', '', '', '', '', '', '', '']));
    } else {
      list.forEach((c) => {
        const sPeak = tpParseHourNum_(c.startPeak);
        const sPost = tpParseHourNum_(c.startPost);
        const dur = Number(c.duration) > 0 ? Number(c.duration) : 2.0;
        const peakStr = sPeak !== null ? (tpFormatHourText_(sPeak) + '–' + tpFormatHourText_(sPeak + dur)) : '';
        const postStr = sPost !== null ? (tpFormatHourText_(sPost) + '–' + tpFormatHourText_(sPost + dur)) : peakStr;
        rows.push(padRow([
          c.cadence || 'MWF',
          c.curriculum || '',
          c.subject || '',
          c.shortLabel || '',
          c.teacher || '',
          peakStr,
          postStr,
          c.popularity || '',
          c.examDate || '',
          c.examLabel || ''
        ]));
      });
    }
  });

  if (sh.getMaxRows() < rows.length) sh.insertRowsAfter(sh.getMaxRows(), rows.length - sh.getMaxRows());
  if (sh.getMaxColumns() < totalWidth) sh.insertColumnsAfter(sh.getMaxColumns(), totalWidth - sh.getMaxColumns());

  const fullRange = sh.getRange(1, 1, rows.length, totalWidth);
  fullRange.setNumberFormat('@');
  fullRange.setValues(rows);
  fullRange.setVerticalAlignment('middle').setWrap(true).setFontFamily('Arial').setFontSize(10);

  sh.getRange(1, 1, 1, totalWidth).merge()
    .setBackground('#A60B2B').setFontColor('#FFFFFF').setFontWeight('bold').setFontSize(12);
  sh.setRowHeight(1, 32);

  sectionRows.forEach((rIdx) => {
    sh.getRange(rIdx, 1, 1, totalWidth).merge()
      .setBackground('#FDF2F4').setFontColor('#A60B2B').setFontWeight('bold').setFontSize(11);
    sh.setRowHeight(rIdx, 26);
  });
  hdrRows.forEach((rIdx) => {
    sh.getRange(rIdx, 1, 1, totalWidth)
      .setBackground('#18181B').setFontColor('#FFFFFF').setFontWeight('bold');
  });

  // Borders on data rows
  sh.getRange(2, 1, rows.length - 1, totalWidth)
    .setBorder(true, true, true, true, true, true, '#E5E7EB', SpreadsheetApp.BorderStyle.SOLID);

  const widths = [82, 130, 230, 165, 135, 115, 115, 85, 120, 200];
  widths.forEach((w, i) => sh.setColumnWidth(i + 1, w));
  sh.setFrozenRows(1);

  return { tabName: TP_TAB_OUT_DRILLING, backupName: prep.backupName, count: courses.length };
}

function exportTimetableOutputsToSheet(payload) {
  if (!payload || typeof payload !== 'object') {
    throw new Error('Missing export payload.');
  }
  const ss = tpOpenPlannerSheet_();
  const seasonName = String(payload.seasonName || 'Active Season');
  const includeDrilling = Boolean(payload.includeDrilling);
  const intCourses = Array.isArray(payload.intensiveCourses) ? payload.intensiveCourses : [];
  const drlCourses = Array.isArray(payload.drillingCourses) ? payload.drillingCourses : [];

  const now = new Date();
  const stamp = Utilities.formatDate(now, 'Asia/Hong_Kong', 'yyyyMMdd_HHmm');
  const nowDisplay = Utilities.formatDate(now, 'Asia/Hong_Kong', 'yyyy-MM-dd HH:mm');

  const writtenTabs = [];
  const backupsCreated = [];

  const intRes = tpWriteOutputIntensiveTab_(ss, seasonName, intCourses, stamp, nowDisplay);
  writtenTabs.push(intRes.tabName);
  if (intRes.backupName) backupsCreated.push(intRes.backupName);

  if (includeDrilling) {
    const drlRes = tpWriteOutputDrillingTab_(ss, seasonName, drlCourses, stamp, nowDisplay);
    writtenTabs.push(drlRes.tabName);
    if (drlRes.backupName) backupsCreated.push(drlRes.backupName);
  }

  const backupMsg = backupsCreated.length > 0
    ? (' Backed up previous tab(s): ' + backupsCreated.join(', ') + '.')
    : '';

  return {
    ok: true,
    sheetUrl: ss.getUrl(),
    sheetName: ss.getName(),
    writtenTabs: writtenTabs,
    backupsCreated: backupsCreated,
    message: 'Exported ' + writtenTabs.join(' & ') + ' to "' + ss.getName() + '".' + backupMsg
  };
}

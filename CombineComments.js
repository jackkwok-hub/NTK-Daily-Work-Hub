/**
 * NTK Daily Work Hub - Script 3: Combine Teacher Comments
 * Shares the teacher list (DROPPED_EMAIL_TEACHERS_LIST) with Tab 1.
 */
const DEFAULT_MASTER_DROPPED_URL = 'https://docs.google.com/spreadsheets/d/15Pj5ywORX337n3IQe89R4K2MTTD41at8WzkporkWo6o/edit?gid=1172561097#gid=1172561097';

function cleanCommentText_(val) {
  if (val === null || val === undefined) return '';
  return String(val).replace(/\s+/g, ' ').trim().toLowerCase();
}

function extractAnySheetId_(input) {
  const raw = String(input || '').trim();
  if (!raw) throw new Error('Please enter a Google Sheet URL or ID.');
  const match = raw.match(/\/spreadsheets\/d\/([a-zA-Z0-9-_]+)/);
  if (match && match[1]) return match[1];
  if (/^[a-zA-Z0-9-_]{20,}$/.test(raw)) return raw;
  throw new Error('Invalid Google Sheet URL or ID.');
}

function getCombineCommentsConfig() {
  const props = PropertiesService.getUserProperties();
  return {
    masterSheetUrl: props.getProperty('MASTER_DROPPED_SHEET_URL') || DEFAULT_MASTER_DROPPED_URL
  };
}

function connectMasterDroppedSheet(urlOrId) {
  const sheetId = extractAnySheetId_(urlOrId);
  const ss = SpreadsheetApp.openById(sheetId);

  const props = PropertiesService.getUserProperties();
  props.setProperty('MASTER_DROPPED_SHEET_ID', sheetId);
  props.setProperty('MASTER_DROPPED_SHEET_URL', ss.getUrl());

  const tabs = ss.getSheets().map((s) => s.getName());
  return {
    ok: true,
    sheetId: sheetId,
    sheetName: ss.getName(),
    sheetUrl: ss.getUrl(),
    tabs: tabs
  };
}

function getMasterTabPeriods(urlOrId, tabName) {
  const sheetId = extractAnySheetId_(urlOrId);
  const ss = SpreadsheetApp.openById(sheetId);
  const sheet = ss.getSheetByName(tabName);
  if (!sheet) throw new Error('Tab "' + tabName + '" not found.');

  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return { ok: true, periods: [] };

  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map((h) => cleanCommentText_(h));
  let monthCol = headers.findIndex((h) => h.includes('month'));
  if (monthCol === -1) monthCol = 0;

  const colValues = sheet.getRange(2, monthCol + 1, lastRow - 1, 1).getValues();
  const seen = {};
  const periods = [];
  colValues.forEach((r) => {
    const raw = String(r[0] || '').replace(/\s+/g, ' ').trim();
    const key = raw.toLowerCase();
    if (raw && !seen[key]) {
      seen[key] = true;
      periods.push(raw);
    }
  });

  return { ok: true, periods: periods };
}

/**
 * Adds a teacher to the shared Tab 1 + Tab 3 list (email optional when added from Tab 3).
 */
function addSharedTeacher(payload) {
  const name = String(payload.name || '').trim();
  const email = String(payload.email || '').trim().toLowerCase();
  const link = String(payload.link || '').trim();

  if (!name) throw new Error('Please enter the teacher name.');
  if (!link) throw new Error('Please enter the Google Sheet link.');

  const list = getTeachersStore_();
  const dup = list.some((t) => {
    if (email && t.email && t.email.toLowerCase() === email) return true;
    return String(t.link || '').trim() === link;
  });
  if (dup) throw new Error('A teacher with this email or sheet link already exists.');

  list.push({ email: email, name: name, link: link });
  saveTeachersStore_(list);

  return { ok: true, teachers: list, message: 'Added ' + name + ' (synced with Tab 1 & Tab 3).' };
}

/**
 * Removes a teacher from the shared Tab 1 + Tab 3 list by email or sheet link.
 */
function removeSharedTeacher(payload) {
  const targetEmail = String((payload && payload.email) || '').trim().toLowerCase();
  const targetLink = String((payload && payload.link) || '').trim();

  const list = getTeachersStore_();
  const filtered = list.filter((t) => {
    if (targetEmail && t.email && t.email.toLowerCase() === targetEmail) return false;
    if (!targetEmail && targetLink && String(t.link || '').trim() === targetLink) return false;
    return true;
  });

  saveTeachersStore_(filtered);
  return { ok: true, teachers: filtered, message: 'Teacher removed (synced with Tab 1 & Tab 3).' };
}

/**
 * Scans all teacher sheets in the shared list (Column O: Comments from Academic)
 * and merges into the selected tab of the master dropped-student sheet.
 */
function runCombineTeacherComments(payload) {
  const sheetId = extractAnySheetId_(payload.masterSheetUrl);
  const tabName = String(payload.tabName || '').trim();
  const targetPeriodInput = String(payload.targetPeriod || '').trim();
  const targetPeriod = cleanCommentText_(targetPeriodInput);

  if (!tabName) throw new Error('Please select a target tab.');
  if (!targetPeriod) throw new Error('Please select or enter a comparison period.');

  const teachers = getTeachersStore_();
  if (teachers.length === 0) throw new Error('No teachers found in the teacher list.');

  const commentMap = {};
  const teacherStudentMap = {};
  let filesScanned = 0;
  let commentsLoaded = 0;
  const scanErrors = [];

  // 1. Read comments from each teacher's Google Sheet
  teachers.forEach((t) => {
    if (!t.link) {
      scanErrors.push({ teacher: t.name, error: 'Missing Google Sheet link' });
      return;
    }

    try {
      const tSheetId = extractAnySheetId_(t.link);
      const ss = SpreadsheetApp.openById(tSheetId);
      const sheet = ss.getSheets()[0];
      filesScanned++;

      const data = sheet.getDataRange().getValues();
      if (data.length <= 1) return;

      const tHeaders = data[0].map((h) => cleanCommentText_(h));
      let commentCol = tHeaders.findIndex((h) => h.includes('comments from academic') || h.includes('academic'));
      if (commentCol === -1) commentCol = 14; // Col O fallback

      for (let i = 1; i < data.length; i++) {
        const monthComparison = cleanCommentText_(data[i][0]); // Col A
        const teacher = cleanCommentText_(data[i][2]);         // Col C
        const studentId = cleanCommentText_(data[i][3]);       // Col D
        const comment = data[i][commentCol];                   // Col O (Comments from Academic)

        if (teacher && studentId && comment !== undefined && String(comment).trim() !== '') {
          const fullKey = monthComparison + '|' + teacher + '|' + studentId;
          const shortKey = teacher + '|' + studentId;
          const cleanComment = String(comment).trim();

          commentMap[fullKey] = cleanComment;
          if (monthComparison === targetPeriod || !teacherStudentMap[shortKey]) {
            teacherStudentMap[shortKey] = cleanComment;
          }
          if (monthComparison === targetPeriod) {
            commentsLoaded++;
          }
        }
      }
    } catch (e) {
      scanErrors.push({ teacher: t.name, error: e.message || 'Unable to open sheet' });
    }
  });

  // 2. Read Master Sheet Tab
  const masterSs = SpreadsheetApp.openById(sheetId);
  const masterSheet = masterSs.getSheetByName(tabName);
  if (!masterSheet) throw new Error('Tab "' + tabName + '" not found in master sheet.');

  const masterData = masterSheet.getDataRange().getValues();
  if (masterData.length <= 1) {
    throw new Error('No data rows found in tab: ' + tabName);
  }

  const mHeaders = masterData[0].map((h) => cleanCommentText_(h));
  let mMonthCol = mHeaders.findIndex((h) => h.includes('month'));
  let mTeacherCol = mHeaders.findIndex((h) => h.includes('teacher'));
  let mIdCol = mHeaders.findIndex((h) => h.includes('student id'));
  let mNameCol = mHeaders.findIndex((h) => h.includes('student name'));
  let mAcademicCol = mHeaders.findIndex((h) => h.includes('remarks - from academic') || h.includes('comments from academic') || h.includes('academic'));

  if (mMonthCol === -1) mMonthCol = 0;       // Col A
  if (mTeacherCol === -1) mTeacherCol = 2;   // Col C
  if (mIdCol === -1) mIdCol = 3;             // Col D
  if (mNameCol === -1) mNameCol = 4;         // Col E
  if (mAcademicCol === -1) mAcademicCol = 15;// Col P fallback

  const targetRange = masterSheet.getRange(2, mAcademicCol + 1, masterData.length - 1, 1);
  const existingBackgrounds = targetRange.getBackgrounds();

  const updatedValues = [];
  const updatedBackgrounds = [];

  let newInsertedCount = 0;
  let preservedCount = 0;
  let periodMatchedRows = 0;
  const insertedDetails = [];

  // 3. Match rows
  for (let i = 1; i < masterData.length; i++) {
    const monthComparison = cleanCommentText_(masterData[i][mMonthCol]);
    const teacherRaw = String(masterData[i][mTeacherCol] || '').trim();
    const studentIdRaw = String(masterData[i][mIdCol] || '').trim();
    const studentNameRaw = mNameCol > -1 ? String(masterData[i][mNameCol] || '').trim() : '';

    const teacher = cleanCommentText_(teacherRaw);
    const studentId = cleanCommentText_(studentIdRaw);

    const fullKey = monthComparison + '|' + teacher + '|' + studentId;
    const shortKey = teacher + '|' + studentId;

    const currentVal = masterData[i][mAcademicCol];
    const hasExistingComment = currentVal !== undefined && String(currentVal).trim() !== '';

    const isTargetPeriod = (monthComparison === targetPeriod);
    const matchedComment = commentMap[fullKey] || (isTargetPeriod ? teacherStudentMap[shortKey] : null);

    if (isTargetPeriod) {
      periodMatchedRows++;
      if (hasExistingComment) {
        updatedValues.push([currentVal]);
        updatedBackgrounds.push(['#d9ead3']); // Preserve existing in light green
        preservedCount++;
      } else if (matchedComment) {
        updatedValues.push([matchedComment]);
        updatedBackgrounds.push([null]);
        newInsertedCount++;
        insertedDetails.push({
          row: i + 1,
          teacher: teacherRaw,
          studentId: studentIdRaw,
          studentName: studentNameRaw,
          comment: matchedComment
        });
      } else {
        updatedValues.push(['']);
        updatedBackgrounds.push([null]);
      }
    } else {
      updatedValues.push([currentVal || '']);
      updatedBackgrounds.push([existingBackgrounds[i - 1][0]]);
    }
  }

  // 4. Batch update
  targetRange.setValues(updatedValues);
  targetRange.setBackgrounds(updatedBackgrounds);

  return {
    ok: true,
    masterName: masterSs.getName(),
    masterUrl: masterSs.getUrl(),
    tabName: tabName,
    period: targetPeriodInput,
    filesScanned: filesScanned,
    totalTeachers: teachers.length,
    commentsLoaded: commentsLoaded,
    periodMatchedRows: periodMatchedRows,
    newInsertedCount: newInsertedCount,
    preservedCount: preservedCount,
    insertedDetails: insertedDetails,
    scanErrors: scanErrors
  };
}
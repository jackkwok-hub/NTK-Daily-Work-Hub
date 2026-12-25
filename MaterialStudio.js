/**
 * NTK Daily Work Hub - Tab 8: Material Studio
 * Connects to KLN Student Base to load active courses for context pre-fill,
 * persists working drafts in UserProperties, and exports .tex files to Drive.
 */

function normalizeMsLevel_(systemStr, levelStr, billName) {
  const hay = (String(systemStr || '') + ' ' + String(levelStr || '') + ' ' + String(billName || '')).toUpperCase();
  if (hay.includes('IB')) {
    if (hay.includes('HL') || /\bIB[12]H\b/.test(hay)) return 'IBDP HL';
    if (hay.includes('SL') || /\bIB[12]S\b/.test(hay)) return 'IBDP SL';
    return 'IBDP';
  }
  if (hay.includes('IGCSE') || hay.includes('GCSE')) return 'IGCSE';
  if (hay.includes('A-LEVEL') || hay.includes('ALEVEL') || hay.includes('GCE') || /\b(AS|A2)\b/.test(hay)) return 'A-LEVEL';
  if (hay.includes('AP')) return 'AP';
  if (hay.includes('MYP')) return 'IB MYP';
  return String(systemStr || levelStr || 'IBDP HL').trim();
}

function normalizeMsSubject_(subjectStr, remarkStr) {
  const s = String(subjectStr || '').trim();
  const r = String(remarkStr || '').toUpperCase();
  if (s) {
    const u = s.toUpperCase();
    if (u.includes('CHEM')) return 'Chemistry';
    if (u.includes('PHYS')) return 'Physics';
    if (u.includes('BIO')) return 'Biology';
    if (u.includes('MATH')) return 'Mathematics';
    if (u.includes('ECON')) return 'Economics';
    if (u.includes('ENG')) return 'English';
    return s;
  }
  if (r.includes('-CHE-')) return 'Chemistry';
  if (r.includes('-PHY-')) return 'Physics';
  if (r.includes('-BIO-')) return 'Biology';
  if (r.includes('-MAT-')) return 'Mathematics';
  if (r.includes('-ECO-')) return 'Economics';
  if (r.includes('-ENG-')) return 'English';
  return 'Chemistry';
}

function getMaterialStudioCourses(monthTab) {
  const props = PropertiesService.getUserProperties();
  const sheetId = props.getProperty('STUDENT_BASE_ID');
  if (!sheetId) {
    return {
      ok: false,
      needsConnection: true,
      message: 'Connect KLN Student Base in Tab 2 (Course Enrollment Analysis) first.',
      months: [],
      selectedMonth: '',
      courses: [],
      teachers: []
    };
  }

  const ss = SpreadsheetApp.openById(sheetId);
  const monthRegex = /^\d{4}-\d{2}$/;
  const months = ss.getSheets()
    .map((s) => s.getName())
    .filter((name) => monthRegex.test(name))
    .sort()
    .reverse();

  if (months.length === 0) {
    return {
      ok: false,
      message: 'No YYYY-MM tabs found in KLN Student Base.',
      months: [],
      selectedMonth: '',
      courses: [],
      teachers: []
    };
  }

  const targetMonth = (monthTab && months.indexOf(monthTab) > -1) ? monthTab : months[0];
  const sheet = ss.getSheetByName(targetMonth);
  const rawData = sheet.getDataRange().getDisplayValues();
  if (rawData.length < 2) {
    return { ok: true, months: months, selectedMonth: targetMonth, courses: [], teachers: [] };
  }

  const headers = rawData[0].map((h) => String(h || '').trim().toLowerCase());
  const idx = {
    studentId: headers.indexOf('student id'),
    studentName: headers.indexOf('student name'),
    system: headers.indexOf('system'),
    subject: headers.indexOf('subject'),
    level: headers.indexOf('level'),
    type: headers.indexOf('type'),
    billName: headers.indexOf('bill name'),
    teacher: headers.indexOf('teacher'),
    remarks: headers.indexOf('lesson remarks')
  };

  const courseMap = {};
  const teacherSet = {};

  for (let i = 1; i < rawData.length; i++) {
    const r = rawData[i];
    const teacher = idx.teacher > -1 ? String(r[idx.teacher] || '').trim() : '';
    const subjectRaw = idx.subject > -1 ? String(r[idx.subject] || '').trim() : '';
    const systemRaw = idx.system > -1 ? String(r[idx.system] || '').trim() : '';
    const levelRaw = idx.level > -1 ? String(r[idx.level] || '').trim() : '';
    const typeRaw = idx.type > -1 ? String(r[idx.type] || '').trim() : '';
    const billRaw = idx.billName > -1 ? String(r[idx.billName] || '').trim() : '';
    const remarkRaw = idx.remarks > -1 ? String(r[idx.remarks] || '').trim() : '';
    const studentKey = idx.studentId > -1
      ? String(r[idx.studentId] || '').trim()
      : (idx.studentName > -1 ? String(r[idx.studentName] || '').trim() : '');

    if (!subjectRaw && !remarkRaw && !billRaw) continue;
    if (teacher) teacherSet[teacher] = true;

    const codeMatch = remarkRaw.match(/(?:HK|KL)-\d{4}-[A-Z]{3}-\d{4}-\d{2}-[A-Z]/i);
    const courseCode = codeMatch ? codeMatch[0].toUpperCase() : '';
    const level = normalizeMsLevel_(systemRaw, levelRaw, billRaw + ' ' + remarkRaw);
    const subject = normalizeMsSubject_(subjectRaw, remarkRaw);

    const groupKey = courseCode
      ? (courseCode + '|' + teacher)
      : (level + '|' + subject + '|' + typeRaw + '|' + teacher + '|' + billRaw);

    if (!courseMap[groupKey]) {
      courseMap[groupKey] = {
        key: groupKey,
        courseCode: courseCode || (typeRaw ? (typeRaw + ' ' + subject) : subject),
        level: level,
        subject: subject,
        type: typeRaw,
        teacher: teacher,
        billName: billRaw,
        students: {},
        lessonCount: 0
      };
    }
    courseMap[groupKey].lessonCount += 1;
    if (studentKey) courseMap[groupKey].students[studentKey] = true;
  }

  const courses = Object.keys(courseMap).map((k) => {
    const c = courseMap[k];
    const stuCount = Object.keys(c.students).length;
    const labelParts = [c.courseCode, c.level + ' ' + c.subject];
    if (c.teacher) labelParts.push(c.teacher);
    if (stuCount > 0) labelParts.push(stuCount + ' stu');
    return {
      key: c.key,
      courseCode: c.courseCode,
      level: c.level,
      subject: c.subject,
      type: c.type,
      teacher: c.teacher,
      billName: c.billName,
      studentCount: stuCount,
      lessonCount: c.lessonCount,
      label: labelParts.join(' | ')
    };
  });

  courses.sort((a, b) => {
    if (a.teacher !== b.teacher) return a.teacher.localeCompare(b.teacher);
    return a.label.localeCompare(b.label);
  });

  const teachers = Object.keys(teacherSet).sort();

  return {
    ok: true,
    sheetName: ss.getName(),
    months: months,
    selectedMonth: targetMonth,
    courses: courses,
    teachers: teachers
  };
}

function getMaterialStudioDraft() {
  const props = PropertiesService.getUserProperties();
  const raw = props.getProperty('MS_WORKING_DRAFT');
  if (!raw) return { ok: true, draft: null };
  try {
    return { ok: true, draft: JSON.parse(raw) };
  } catch (e) {
    return { ok: true, draft: null };
  }
}

function saveMaterialStudioDraft(payload) {
  const props = PropertiesService.getUserProperties();
  const tz = Session.getScriptTimeZone() || 'Asia/Hong_Kong';
  const nowStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm');
  const draft = {
    mode: String(payload.mode || 'combined'),
    syllabusId: String(payload.syllabusId || 'ibdp_chem_2025'),
    level: String(payload.level || 'IBDP HL'),
    subject: String(payload.subject || 'Chemistry'),
    syllabusCode: String(payload.syllabusCode || ''),
    topic: String(payload.topic || ''),
    classCode: String(payload.classCode || ''),
    studentName: String(payload.studentName || ''),
    date: String(payload.date || ''),
    duration: Number(payload.duration || 30),
    targetMarks: Number(payload.targetMarks || 12),
    latex: String(payload.latex || ''),
    savedAt: nowStr
  };
  props.setProperty('MS_WORKING_DRAFT', JSON.stringify(draft));
  return { ok: true, savedAt: nowStr, message: 'Draft saved (' + nowStr + ').' };
}

function getMaterialStudioSyllabi() {
  const props = PropertiesService.getUserProperties();
  const raw = props.getProperty('MS_CUSTOM_SYLLABI');
  if (!raw) return { ok: true, customSyllabi: [] };
  try {
    const parsed = JSON.parse(raw);
    return { ok: true, customSyllabi: Array.isArray(parsed) ? parsed : [] };
  } catch (e) {
    return { ok: true, customSyllabi: [] };
  }
}

function saveMaterialStudioSyllabi(customList) {
  const props = PropertiesService.getUserProperties();
  const list = Array.isArray(customList) ? customList : [];
  const sanitized = list.map((s) => ({
    id: String(s.id || ('custom_' + Date.now())),
    name: String(s.name || 'Untitled Syllabus').trim(),
    level: String(s.level || '').trim(),
    subject: String(s.subject || '').trim(),
    groups: Array.isArray(s.groups)
      ? s.groups.map((g) => ({
          label: String(g.label || 'Topics').trim(),
          topics: Array.isArray(g.topics)
            ? g.topics.map((t) => ({
                code: String(t.code || '').trim(),
                title: String(t.title || '').trim()
              })).filter((t) => t.code || t.title)
            : []
        })).filter((g) => g.topics.length > 0)
      : []
  })).filter((s) => s.name);

  props.setProperty('MS_CUSTOM_SYLLABI', JSON.stringify(sanitized));
  return {
    ok: true,
    customSyllabi: sanitized,
    message: 'Saved ' + sanitized.length + ' custom syllabus(es).'
  };
}

function saveMaterialStudioTexToDrive(payload) {
  const filename = String(payload.filename || 'NTK_Material').replace(/[\\/:*?"<>|]+/g, '_') + '.tex';
  const content = String(payload.content || '');
  if (!content.trim()) throw new Error('LaTeX source is empty.');

  const rootName = 'Gemini Made Materials';
  const rootIter = DriveApp.getFoldersByName(rootName);
  const rootFolder = rootIter.hasNext() ? rootIter.next() : DriveApp.createFolder(rootName);

  const subName = 'Material Studio';
  const subIter = rootFolder.getFoldersByName(subName);
  const targetFolder = subIter.hasNext() ? subIter.next() : rootFolder.createFolder(subName);

  const existing = targetFolder.getFilesByName(filename);
  let file;
  if (existing.hasNext()) {
    file = existing.next();
    file.setContent(content);
  } else {
    file = targetFolder.createFile(filename, content, MimeType.PLAIN_TEXT);
  }

  return {
    ok: true,
    fileName: file.getName(),
    fileUrl: file.getUrl(),
    folderName: rootName + ' / ' + subName,
    message: 'Saved ' + file.getName() + ' to ' + rootName + ' / ' + subName
  };
}

function getOrCreateSubfolder_(parentFolder, exactName) {
  const iter = parentFolder.getFoldersByName(exactName);
  if (iter.hasNext()) return iter.next();
  return parentFolder.createFolder(exactName);
}

function sanitizeMaterialSlug_(str, maxLen) {
  const clean = String(str || '')
    .trim()
    .replace(/[\\/:*?"<>|]+/g, '')
    .replace(/\s+/g, '_')
    .replace(/_+/g, '_')
    .replace(/^_+|_+$/g, '');
  return maxLen ? clean.slice(0, maxLen) : clean;
}

function resolveMaterialDriveRoute_(payload) {
  const mode = String(payload.mode || 'combined').toLowerCase();
  const modeFolder = mode === 'notes'
    ? 'Notes'
    : (mode === 'worksheet' ? 'Worksheets & MS' : 'Combined');

  const level = String(payload.level || '').trim();
  const subject = String(payload.subject || '').trim();
  const syllabusId = String(payload.syllabusId || '').trim();
  const syllabusName = String(payload.syllabusName || '').trim();
  const hay = (level + ' ' + subject + ' ' + syllabusId + ' ' + syllabusName).toUpperCase();
  const subjUp = subject.toUpperCase();

  // 1. IBDP Chemistry -> Notes | Worksheets & MS | Combined
  if (hay.includes('IB') && (subjUp.includes('CHEM') || hay.includes('CHEM'))) {
    return {
      pathSegments: ['IBDP Chemistry', modeFolder],
      curriculumLabel: 'IBDP Chemistry'
    };
  }

  // 2. GCE AL Chemistry -> Edexcel | AQA -> Notes | Worksheets & MS | Combined
  if ((hay.includes('A-LEVEL') || hay.includes('ALEVEL') || hay.includes('GCE') || hay.includes('IAL') || /\b(AS|A2)\b/.test(hay)) &&
      (subjUp.includes('CHEM') || hay.includes('CHEM'))) {
    const board = hay.includes('AQA') ? 'AQA' : 'Edexcel';
    return {
      pathSegments: ['GCE AL Chemistry', board, modeFolder],
      curriculumLabel: 'GCE AL Chemistry (' + board + ')'
    };
  }

  // 3. IGCSE Sciences -> Chemistry | Physics | Biology -> Notes | Worksheets & MS | Combined
  if (hay.includes('IGCSE') || hay.includes('GCSE')) {
    let igSubj = 'Chemistry';
    if (subjUp.includes('PHYS') || hay.includes('PHYS')) igSubj = 'Physics';
    else if (subjUp.includes('BIO') || hay.includes('BIO')) igSubj = 'Biology';
    return {
      pathSegments: ['IGCSE Sciences', igSubj, modeFolder],
      curriculumLabel: 'IGCSE Sciences - ' + igSubj
    };
  }

  // 4. General fallback for any other custom syllabus
  const fallbackCurr = (level && subject) ? (level + ' ' + subject) : (level || subject || 'General');
  return {
    pathSegments: [fallbackCurr, modeFolder],
    curriculumLabel: fallbackCurr
  };
}

function buildMaterialPdfMeta_(payload) {
  const tz = Session.getScriptTimeZone() || 'Asia/Hong_Kong';
  const todayHk = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const dateStr = /^\d{4}-\d{2}-\d{2}$/.test(String(payload.date || '').trim())
    ? String(payload.date).trim()
    : todayHk;

  const studentNameRaw = String(payload.studentName || '').trim();
  const topicCode = String(payload.syllabusCode || '').trim();
  const topicTitleRaw = String(payload.topic || '').trim();
  const mode = String(payload.mode || 'combined').toLowerCase();
  const view = String(payload.view || 'student').toLowerCase();

  let typeLabel = mode === 'notes' ? 'Notes' : (mode === 'worksheet' ? 'Worksheet' : 'Combined');
  if (view === 'markscheme') typeLabel = 'MarkScheme';
  else if (view === 'full' && mode === 'worksheet') typeLabel = 'Worksheet_MS';

  let cleanTitle = topicTitleRaw;
  if (topicCode && cleanTitle) {
    const codeEsc = topicCode.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    cleanTitle = cleanTitle.replace(new RegExp('^' + codeEsc + '\\s*[—–:\\-]?\\s*', 'i'), '').trim();
  }
  const codePart = sanitizeMaterialSlug_(topicCode, 20);
  const titlePart = sanitizeMaterialSlug_(cleanTitle, 40);
  const studentPart = sanitizeMaterialSlug_(studentNameRaw, 32);
  const isTestMode = getTestMode_();

  const nameParts = [dateStr];
  if (studentPart) nameParts.push(studentPart);
  if (codePart) nameParts.push(codePart);
  if (titlePart) nameParts.push(titlePart);
  if (!codePart && !titlePart) nameParts.push('Material');
  nameParts.push(typeLabel);

  return {
    tz: tz,
    dateStr: dateStr,
    studentNameRaw: studentNameRaw,
    topicCode: topicCode,
    topicTitleRaw: topicTitleRaw,
    mode: mode,
    view: view,
    typeLabel: typeLabel,
    isTestMode: isTestMode,
    fileName: (isTestMode ? '[TEST]_' : '') + nameParts.join('_') + '.pdf'
  };
}

/**
 * Renders standalone Material Studio HTML to a real vector PDF Blob via the Cloud Run Playwright service.
 */
function renderPdfViaCloudRun(html, footerLeft) {
  const htmlStr = String(html || '').trim();
  if (!htmlStr) throw new Error('HTML content is empty.');

  const cfg = getPdfRendererConfig_();
  if (!cfg.url) {
    throw new Error('Cloud Run PDF Renderer URL is not configured. Open Settings (Tab 00).');
  }
  if (!cfg.apiKey) {
    throw new Error('PDF Renderer API Key is missing. Open Settings (Tab 00) and save your API key.');
  }

  const res = UrlFetchApp.fetch(cfg.url, {
    method: 'post',
    contentType: 'application/json',
    headers: { 'X-API-Key': cfg.apiKey },
    payload: JSON.stringify({
      html: htmlStr,
      footerLeft: String(footerLeft || ''),
      marginTop: '12mm',
      marginBottom: '18mm',
      marginLeft: '14mm',
      marginRight: '14mm'
    }),
    muteHttpExceptions: true
  });

  const code = res.getResponseCode();
  if (code === 401) {
    throw new Error('Unauthorized (HTTP 401): Please check your PDF Renderer API Key in Settings (Tab 00).');
  }
  if (code !== 200) {
    throw new Error('Cloud Run PDF render failed (HTTP ' + code + '): ' + (res.getContentText() || '').slice(0, 180));
  }

  return res.getBlob().setContentType('application/pdf');
}

function saveMaterialBlobToDrive_(blob, payload, meta) {
  blob.setName(meta.fileName);

  const rootFolderId = getMaterialsRootFolderId_();
  const rootFolder = DriveApp.getFolderById(rootFolderId);
  const route = resolveMaterialDriveRoute_(payload);

  let targetFolder = rootFolder;
  const folderPathParts = [rootFolder.getName()];

  if (meta.isTestMode) {
    targetFolder = getOrCreateSubfolder_(rootFolder, '_TEST');
    folderPathParts.push('_TEST');
  } else {
    route.pathSegments.forEach((seg) => {
      targetFolder = getOrCreateSubfolder_(targetFolder, seg);
      folderPathParts.push(seg);
    });
  }

  const file = targetFolder.createFile(blob);

  const description = [
    'Student: ' + (meta.studentNameRaw || 'General'),
    'Date: ' + meta.dateStr,
    'Curriculum: ' + route.curriculumLabel,
    'Type: ' + meta.typeLabel,
    'Topic: ' + (meta.topicTitleRaw || meta.topicCode || 'N/A')
  ].join(' | ');
  file.setDescription(description);

  const folderPath = folderPathParts.join(' / ');
  clearMaterialDirectoryCache_();

  const entry = {
    id: file.getId(),
    name: file.getName(),
    url: file.getUrl(),
    folderName: targetFolder.getName(),
    folderUrl: targetFolder.getUrl(),
    folderPath: folderPath,
    curriculum: route.curriculumLabel,
    subject: String(payload.subject || '').trim() || route.curriculumLabel,
    type: meta.mode === 'notes' ? 'Notes' : (meta.mode === 'worksheet' ? 'Worksheets & MS' : 'Combined'),
    date: meta.dateStr,
    student: meta.studentNameRaw || 'General',
    topic: meta.topicTitleRaw || meta.topicCode || file.getName(),
    description: description,
    lastUpdated: Utilities.formatDate(new Date(), meta.tz, 'yyyy-MM-dd HH:mm'),
    isTest: meta.isTestMode
  };

  return {
    ok: true,
    isTest: meta.isTestMode,
    fileId: file.getId(),
    fileName: file.getName(),
    url: file.getUrl(),
    fileUrl: file.getUrl(),
    folderUrl: targetFolder.getUrl(),
    folderPath: folderPath,
    description: description,
    entry: entry,
    message: (meta.isTestMode ? '[TEST MODE] ' : '') + 'Saved ' + file.getName() + ' → ' + folderPath
  };
}

/**
 * Renders Material Studio HTML via Cloud Run Playwright and auto-files the PDF into Teaching Materials on Drive.
 */
function saveMaterialPdfToDrive(payload) {
  const meta = buildMaterialPdfMeta_(payload);
  const blob = renderPdfViaCloudRun(payload.html, payload.footerLeft);
  return saveMaterialBlobToDrive_(blob, payload, meta);
}

/**
 * Renders Material Studio HTML via Cloud Run Playwright and returns base64 PDF + filename for direct browser download.
 */
function downloadMaterialPdf(payload) {
  const meta = buildMaterialPdfMeta_(payload);
  const blob = renderPdfViaCloudRun(payload.html, payload.footerLeft);
  return {
    ok: true,
    isTest: meta.isTestMode,
    fileName: meta.fileName,
    pdfBase64: Utilities.base64Encode(blob.getBytes())
  };
}

/**
 * Receives a client-uploaded base64 PDF from Material Studio, auto-routes it into
 * the configured Teaching Materials Drive folder (or _TEST when Global Test Mode is ON).
 */
function saveMaterialToDrive(payload) {
  const base64Data = String(payload.pdfBase64 || '').trim();
  if (!base64Data) throw new Error('No PDF data received.');
  const meta = buildMaterialPdfMeta_(payload);
  const bytes = Utilities.base64Decode(base64Data);
  const blob = Utilities.newBlob(bytes, 'application/pdf', meta.fileName);
  return saveMaterialBlobToDrive_(blob, payload, meta);
}

function clearMaterialDirectoryCache_() {
  try {
    const cache = CacheService.getUserCache();
    const rootId = getMaterialsRootFolderId_();
    cache.remove('MS_DIR_LIVE_' + rootId);
    cache.remove('MS_DIR_TEST_' + rootId);
  } catch (e) {}
}

function normalizeMaterialType_(rawType, pathSegments) {
  const joined = (String(rawType || '') + ' ' + (pathSegments || []).join(' ')).toLowerCase();
  if (joined.includes('worksheet') || /\bms\b/.test(joined)) return 'Worksheets & MS';
  if (joined.includes('note') && !joined.includes('combined')) return 'Notes';
  if (joined.includes('combined')) return 'Combined';
  return 'Combined';
}

function parseMaterialDescription_(desc) {
  const out = {};
  String(desc || '').split('|').forEach((part) => {
    const idx = part.indexOf(':');
    if (idx === -1) return;
    const k = part.slice(0, idx).trim().toLowerCase();
    const v = part.slice(idx + 1).trim();
    if (k && v) out[k] = v;
  });
  return out;
}

function scanMaterialFolderRecursive_(folder, pathSegments, isTestMode, outList, tz) {
  const folderName = folder.getName();
  const folderUrl = folder.getUrl();
  const folderPath = pathSegments.join(' / ');

  const files = folder.getFiles();
  while (files.hasNext()) {
    const file = files.next();
    if (file.isTrashed()) continue;

    const name = file.getName();
    const isTestFile = name.indexOf('[TEST]_') === 0 || pathSegments.indexOf('_TEST') > -1;
    if (!isTestMode && isTestFile) continue;

    const desc = file.getDescription() || '';
    const meta = parseMaterialDescription_(desc);

    // Date fallback from filename YYYY-MM-DD or file lastUpdated
    let dateStr = meta.date || '';
    if (!/^\d{4}-\d{2}-\d{2}$/.test(dateStr)) {
      const dm = name.match(/(\d{4}-\d{2}-\d{2})/);
      dateStr = dm ? dm[1] : Utilities.formatDate(file.getLastUpdated(), tz, 'yyyy-MM-dd');
    }

    // Derive curriculum & subject from metadata or folder hierarchy (pathSegments[0] = root)
    const relSegs = pathSegments.slice(1).filter((s) => s !== '_TEST');
    const typeLabel = normalizeMaterialType_(meta.type || name, relSegs);
    const nonTypeSegs = relSegs.filter((s) => !/^(notes|worksheets & ms|combined)$/i.test(s));
    const curriculum = meta.curriculum || nonTypeSegs.join(' — ') || (isTestFile ? 'Test Sandbox' : 'General');

    let subject = 'Chemistry';
    const currUp = curriculum.toUpperCase();
    if (currUp.includes('PHYS')) subject = 'Physics';
    else if (currUp.includes('BIO')) subject = 'Biology';
    else if (currUp.includes('CHEM')) subject = 'Chemistry';
    else if (currUp.includes('MATH')) subject = 'Mathematics';
    else subject = curriculum;

    // Student & Topic fallback from filename when Description is absent
    let student = meta.student || '';
    let topic = meta.topic || '';
    if (!student || !topic) {
      const stripped = name.replace(/^\[TEST\]_/, '').replace(/\.pdf$/i, '').replace(/\.tex$/i, '');
      const parts = stripped.split('_').filter(Boolean);
      // Format: [YYYY-MM-DD, (optional Student), Topic..., Type]
      if (parts.length >= 3 && /^\d{4}-\d{2}-\d{2}$/.test(parts[0])) {
        const middle = parts.slice(1, parts.length - 1);
        if (!student) {
          if (middle.length >= 2 && !/^[SR]\d|^Topic|^Unit|^\d/i.test(middle[0])) {
            student = middle[0].replace(/-/g, ' ');
            if (!topic) topic = middle.slice(1).join(' ');
          } else {
            student = 'General';
            if (!topic) topic = middle.join(' ');
          }
        } else if (!topic) {
          topic = middle.join(' ');
        }
      }
    }
    if (!student) student = 'General';
    if (!topic) topic = name.replace(/\.pdf$/i, '');

    outList.push({
      id: file.getId(),
      name: name,
      url: file.getUrl(),
      folderName: folderName,
      folderUrl: folderUrl,
      folderPath: folderPath,
      curriculum: curriculum,
      subject: subject,
      type: typeLabel,
      date: dateStr,
      student: student,
      topic: topic,
      description: desc,
      lastUpdated: Utilities.formatDate(file.getLastUpdated(), tz, 'yyyy-MM-dd HH:mm'),
      isTest: isTestFile
    });
  }

  const subfolders = folder.getFolders();
  while (subfolders.hasNext()) {
    const sub = subfolders.next();
    if (sub.isTrashed()) continue;
    const subName = sub.getName();
    if (!isTestMode && subName === '_TEST') continue;
    scanMaterialFolderRecursive_(sub, pathSegments.concat([subName]), isTestMode, outList, tz);
  }
}

/**
 * Recursively scans the configured Teaching Materials Drive folder and returns
 * a flat list of saved materials (cached for 5 minutes unless forceRefresh=true).
 */
function listSavedMaterials(forceRefresh) {
  const isTestMode = getTestMode_();
  const rootFolderId = getMaterialsRootFolderId_();
  const cacheKey = (isTestMode ? 'MS_DIR_TEST_' : 'MS_DIR_LIVE_') + rootFolderId;
  const cache = CacheService.getUserCache();

  if (!forceRefresh) {
    try {
      const cached = cache.get(cacheKey);
      if (cached) {
        const parsed = JSON.parse(cached);
        if (parsed && Array.isArray(parsed.items)) {
          parsed.fromCache = true;
          return parsed;
        }
      }
    } catch (e) {}
  }

  const rootFolder = DriveApp.getFolderById(rootFolderId);
  const tz = Session.getScriptTimeZone() || 'Asia/Hong_Kong';
  const items = [];
  scanMaterialFolderRecursive_(rootFolder, [rootFolder.getName()], isTestMode, items, tz);

  // Default sort: newest date first, then newest lastUpdated
  items.sort((a, b) => (b.date || '').localeCompare(a.date || '') || (b.lastUpdated || '').localeCompare(a.lastUpdated || ''));

  const result = {
    ok: true,
    isTest: isTestMode,
    rootFolderName: rootFolder.getName(),
    rootFolderUrl: rootFolder.getUrl(),
    scannedAt: Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm'),
    fromCache: false,
    items: items
  };

  try {
    const serialized = JSON.stringify(result);
    if (serialized.length < 95000) {
      cache.put(cacheKey, serialized, 300);
    }
  } catch (e) {}

  return result;
}

/**
 * Moves a saved material file to Drive Trash.
 * In Test Mode, only [TEST]_ files may be trashed to protect production teaching files.
 */
function trashSavedMaterial(fileId) {
  const id = String(fileId || '').trim();
  if (!id) throw new Error('Missing file ID.');
  const file = DriveApp.getFileById(id);
  const name = file.getName();
  const isTestMode = getTestMode_();

  if (isTestMode && name.indexOf('[TEST]_') !== 0) {
    throw new Error('Test Mode ON: Only [TEST]_ files can be trashed. Disable Test Mode to delete production files.');
  }

  file.setTrashed(true);
  clearMaterialDirectoryCache_();
  return {
    ok: true,
    id: id,
    fileName: name,
    message: 'Moved "' + name + '" to Drive Trash.'
  };
}

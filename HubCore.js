/**
 * NTK Daily Work Hub - HubCore.js
 * Centralized services shared across all tabs:
 *   - Global Test Mode (persisted in UserProperties)
 *   - Centralized Email Sender (sendHubEmail_) & Spreadsheet Sharing Guard (shareHubSpreadsheet_)
 *   - Centralized Staff Directory (Teachers, ES Team, Accounts / Other) with auto-migration of Dropped Sheet links
 *   - Permanent Tab Numbering (01-08, Settings 00) + Custom Renaming & Reordering
 *   - Shared Utilities (extractSheetId_, escapeHtmlServer_, resolveStaffEmail_)
 */

const HUB_TEST_EMAIL = 'jack.kwok@ntk.edu.hk';
const HUB_DEFAULT_MATERIALS_FOLDER_URL = 'https://drive.google.com/drive/folders/1ufMso580_PNrpCI4Yvgml7ug9nV-B7pw';
const HUB_DEFAULT_PDF_RENDERER_URL = 'https://ntk-pdf-renderer-ba2q6ktp6a-df.a.run.app/render-pdf';

const HUB_DEFAULT_STAFF = [
  // Teachers (18)
  { id: 'st_christine_qi', fullName: 'Christine Qi', firstName: 'Christine', email: 'christine.qi@ntk.edu.hk', group: 'Teachers', link: 'https://docs.google.com/spreadsheets/d/1A3e-w-6MK8slH5VT_x-zEDd8aLbXUk6uwsM-cMutw1Y/edit?gid=0#gid=0' },
  { id: 'st_edward_li', fullName: 'Edward Li', firstName: 'Edward', email: 'edward.li@ntk.edu.hk', group: 'Teachers', link: 'https://docs.google.com/spreadsheets/d/1BxrKZzjLC5pWk55ULKQ1Ep43V-dzRIjB6NrFu0YJOLc/edit?gid=0#gid=0' },
  { id: 'st_eric_wu', fullName: 'Eric Wu', firstName: 'Eric', email: 'eric.wu@ntk.edu.hk', group: 'Teachers', link: 'https://docs.google.com/spreadsheets/d/17k5ViZyjE-SDYWjMcUWoalI5SwcQrMljXATKRc3he4M/edit?gid=0#gid=0' },
  { id: 'st_grace_jefferd', fullName: 'Grace Jefferd', firstName: 'Grace', email: 'grace.jefferd@ntk.edu.hk', group: 'Teachers', link: 'https://docs.google.com/spreadsheets/d/11EzRh8svG8CDS9kBI9wrtVE6mKzVvSSHtnNci_fuUfQ/edit?gid=0#gid=0' },
  { id: 'st_hellen_suhadi', fullName: 'Hellen Suhadi', firstName: 'Hellen', email: 'hellen.suhadi@ntk.edu.hk', group: 'Teachers', link: 'https://docs.google.com/spreadsheets/d/1DtvBKESf_4wr3uKnEBotu6cS7ZA82LcWoZ_j19dr1q0/edit?gid=0#gid=0' },
  { id: 'st_jack_kwok', fullName: 'Jack Kwok', firstName: 'Jack', email: 'jack.kwok@ntk.edu.hk', group: 'Teachers', link: 'https://docs.google.com/spreadsheets/d/1Ec1qo2ldOtl4y6hMpeFhpBM5fnQGTgojuZImuFyqgHI/edit?gid=0#gid=0' },
  { id: 'st_kenny_lau', fullName: 'Kenny Lau', firstName: 'Kenny', email: 'kenny.lau@ntk.edu.hk', group: 'Teachers', link: 'https://docs.google.com/spreadsheets/d/1GWenw__5Zzi4QgMezxNgYeSuB4h9R1IBKPh7bHni1bo/edit?gid=0#gid=0' },
  { id: 'st_leo_lei', fullName: 'Leo Lei', firstName: 'Leo', email: 'leo.lei@ntk.edu.hk', group: 'Teachers', link: 'https://docs.google.com/spreadsheets/d/14LxzaevN8qaIfYahsn6dmWYN-mbLkJRIF7-gGUEIGWo/edit?usp=drive_web&ouid=114923598367461367925' },
  { id: 'st_leo_quaintmere', fullName: 'Leo Quaintmere', firstName: 'Leo', email: 'leo.quaintmere@ntk.edu.hk', group: 'Teachers', link: 'https://docs.google.com/spreadsheets/d/15j9e4v2AJRueHZMfeFBWEsgWkGkiQv46p8BLz5AI_G8/edit' },
  { id: 'st_lorraine_chan', fullName: 'Lorraine Chan', firstName: 'Lorraine', email: 'lorraine.chan@ntk.edu.hk', group: 'Teachers', link: 'https://docs.google.com/spreadsheets/d/1JuWLHY58hZnqP0Mt1C0I_VRyWXlgvjNkY9GlMHxjh5U/edit?usp=drive_web&ouid=114923598367461367925' },
  { id: 'st_lucas_fan', fullName: 'Lucas Fan', firstName: 'Lucas', email: 'lucas.fan@ntk.edu.hk', group: 'Teachers', link: 'https://docs.google.com/spreadsheets/d/1JJhtDA3QbW2zyC8eiiETotjCxGq3FUOFcLrHefXsltc/edit?usp=drive_web&ouid=114923598367461367925' },
  { id: 'st_rachel_lui', fullName: 'Rachel Lui', firstName: 'Rachel', email: 'rachel.lui@ntk.edu.hk', group: 'Teachers', link: 'https://docs.google.com/spreadsheets/d/16iNky5kybHP5abVW3w2oRiR75YDv01ajLrAP_H8RVIw/edit?usp=drive_web&ouid=114923598367461367925' },
  { id: 'st_ryon_chan', fullName: 'Ryon Chan', firstName: 'Ryon', email: 'ryon.chan@ntk.edu.hk', group: 'Teachers', link: 'https://docs.google.com/spreadsheets/d/1NgjQrovtIHCDWINHvna4peftOKO_3-JU7MCm7mswf6E/edit?usp=drive_web&ouid=114923598367461367925' },
  { id: 'st_vincent_wong', fullName: 'Vincent Wong', firstName: 'Vincent', email: 'vincent.wong@ntk.edu.hk', group: 'Teachers', link: 'https://docs.google.com/spreadsheets/d/1OM5RWo9tIF6F3SJARIVGZ4xaRGJeI5eZCBAZQXSm-Ko/edit?usp=drive_web&ouid=114923598367461367925' },
  { id: 'st_cici_yan', fullName: 'Cici Yan', firstName: 'Cici', email: 'cici.yan@ntk.edu.hk', group: 'Teachers', link: 'https://docs.google.com/spreadsheets/d/1JSONDZpIWEddVlDsQt_rm5XBbpKffff_6UxJZ0y8Zws/edit?gid=0#gid=0' },
  { id: 'st_nicholas_hui', fullName: 'Nicholas Hui', firstName: 'Nicholas', email: 'nicholas.hui@ntk.edu.hk', group: 'Teachers', link: 'https://docs.google.com/spreadsheets/d/1NYJ8ImKvKOFfUYFDL7Pc2HjWwEXSIPwpdrBxUH9iYD8/edit?gid=0#gid=0' },
  { id: 'st_jaime_glinoga', fullName: 'Jaime Glinoga', firstName: 'Jaime', email: 'jaime.glinoga@ntk.edu.hk', group: 'Teachers', link: 'https://docs.google.com/spreadsheets/d/12bBWgtgy0CJefd5lFEh2j9_KZ37LI_5nsM5-yjreapY/edit' },
  { id: 'st_martin_li', fullName: 'Martin Li', firstName: 'Martin', email: 'martin.li@ntk.edu.hk', group: 'Teachers', link: 'https://docs.google.com/spreadsheets/d/1Aho9wao3xZkW8Nq7kP3avDmOBUmsHCPlXtHjgnvPNwc/edit?gid=0#gid=0' },
  // ES Team (4)
  { id: 'st_cynthia_lau', fullName: 'Cynthia Lau', firstName: 'Cynthia', email: 'cynthia.lau@ntk.edu.hk', group: 'ES Team', link: '' },
  { id: 'st_kyle_long', fullName: 'Kyle Long', firstName: 'Kyle', email: 'kyle.long@ntk.edu.hk', group: 'ES Team', link: '' },
  { id: 'st_ofee_luo', fullName: 'Ofee Luo', firstName: 'Ofee', email: 'ofee.luo@ntk.edu.hk', group: 'ES Team', link: '' },
  { id: 'st_roy_leung', fullName: 'Roy Leung', firstName: 'Roy', email: 'roy.leung@ntk.edu.hk', group: 'ES Team', link: '' },
  // Accounts / Other (1)
  { id: 'st_accounts', fullName: 'Accounts', firstName: 'Accounts', email: 'account@ntk.edu.hk', group: 'Accounts / Other', link: '' }
];

const HUB_DEFAULT_TABS = [
  { id: 'emails', num: '01', label: 'Dropped Student Emails', icon: '&#9993;' },
  { id: 'enrollment', num: '02', label: 'Course Enrollment Analysis', icon: '&#128202;' },
  { id: 'comments', num: '03', label: 'Combine Teacher Comments', icon: '&#128172;' },
  { id: 'tracker', num: '04', label: 'Teacher Remarks', icon: '&#128221;' },
  { id: 'dispatcher', num: '05', label: 'Report Dispatcher', icon: '&#128640;' },
  { id: 'feedback', num: '06', label: 'Course Feedback', icon: '&#128203;' },
  { id: 'vault', num: '07', label: 'Quick Links & Vault', icon: '&#128273;' },
  { id: 'materials', num: '08', label: 'Material Studio', icon: '&#128196;' },
  { id: 'explorer', num: '09', label: 'Data Explorer & Analytics', icon: '&#128269;' },
  { id: 'timetable', num: '10', label: 'Timetable Planner', icon: '&#128197;' },
  { id: 'recommendations', num: '11', label: 'Recommendation Lists', icon: '&#11088;' }
];

/* ==================== SHARED UTILITIES ==================== */

function escapeHtmlServer_(str) {
  return String(str === null || str === undefined ? '' : str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function extractSheetId_(input) {
  const raw = String(input || '').trim();
  if (!raw) throw new Error('Please enter a Google Sheet URL or ID.');
  const match = raw.match(/\/spreadsheets\/d\/([a-zA-Z0-9-_]+)/);
  if (match && match[1]) return match[1];
  if (/^[a-zA-Z0-9-_]{20,}$/.test(raw)) return raw;
  throw new Error('Invalid Google Sheet URL or ID.');
}

function extractDriveFolderId_(input) {
  const raw = String(input || '').trim();
  if (!raw) throw new Error('Please enter a Google Drive Folder URL or ID.');
  const mFolder = raw.match(/\/folders\/([a-zA-Z0-9-_]+)/);
  if (mFolder && mFolder[1]) return mFolder[1];
  const mQuery = raw.match(/[?&]id=([a-zA-Z0-9-_]+)/);
  if (mQuery && mQuery[1]) return mQuery[1];
  if (/^[a-zA-Z0-9-_]{15,}$/.test(raw)) return raw;
  throw new Error('Invalid Google Drive Folder URL or ID.');
}

function getMaterialsFolderUrl_() {
  const saved = PropertiesService.getUserProperties().getProperty('HUB_MATERIALS_FOLDER_URL');
  return (saved && saved.trim()) ? saved.trim() : HUB_DEFAULT_MATERIALS_FOLDER_URL;
}

function getMaterialsRootFolderId_() {
  return extractDriveFolderId_(getMaterialsFolderUrl_());
}

function saveMaterialsFolderSetting(urlOrId) {
  const raw = String(urlOrId || '').trim() || HUB_DEFAULT_MATERIALS_FOLDER_URL;
  const folderId = extractDriveFolderId_(raw);
  const folder = DriveApp.getFolderById(folderId);
  const canonicalUrl = folder.getUrl();
  PropertiesService.getUserProperties().setProperty('HUB_MATERIALS_FOLDER_URL', canonicalUrl);
  return {
    ok: true,
    folderId: folderId,
    folderName: folder.getName(),
    folderUrl: canonicalUrl,
    message: 'Saved Teaching Materials Root Folder: ' + folder.getName()
  };
}

function getRecommendationsFolderUrl_() {
  const saved = PropertiesService.getUserProperties().getProperty('HUB_RECOMMENDATIONS_FOLDER_URL');
  return (saved && saved.trim()) ? saved.trim() : '';
}

function saveRecommendationsFolderSetting(urlOrId) {
  const raw = String(urlOrId || '').trim();
  if (!raw) {
    PropertiesService.getUserProperties().deleteProperty('HUB_RECOMMENDATIONS_FOLDER_URL');
    return {
      ok: true,
      folderId: '',
      folderName: 'Auto-create "NTK Recommendation Lists"',
      folderUrl: '',
      message: 'Cleared custom folder (will auto-create/use "NTK Recommendation Lists" in Drive).'
    };
  }
  const folderId = extractDriveFolderId_(raw);
  const folder = DriveApp.getFolderById(folderId);
  const canonicalUrl = folder.getUrl();
  PropertiesService.getUserProperties().setProperty('HUB_RECOMMENDATIONS_FOLDER_URL', canonicalUrl);
  return {
    ok: true,
    folderId: folderId,
    folderName: folder.getName(),
    folderUrl: canonicalUrl,
    message: 'Saved Recommendation Lists Folder: ' + folder.getName()
  };
}

function getPdfRendererConfig_() {
  const props = PropertiesService.getUserProperties();
  const savedUrl = String(props.getProperty('HUB_PDF_RENDERER_URL') || '').trim();
  const savedKey = String(props.getProperty('HUB_PDF_RENDERER_KEY') || '').trim();
  return {
    url: savedUrl || HUB_DEFAULT_PDF_RENDERER_URL,
    apiKey: savedKey,
    hasApiKey: Boolean(savedKey)
  };
}

function normalizePdfRendererUrl_(rawUrl) {
  let u = String(rawUrl || '').trim();
  if (!u) return HUB_DEFAULT_PDF_RENDERER_URL;
  u = u.replace(/\/+$/, '');
  if (!/\/render-pdf$/i.test(u)) {
    u = u.replace(/\/health$/i, '') + '/render-pdf';
  }
  return u;
}

function savePdfRendererSettings(payload) {
  const props = PropertiesService.getUserProperties();
  const url = normalizePdfRendererUrl_(payload && payload.url);
  const apiKey = String((payload && payload.apiKey) || '').trim();
  props.setProperty('HUB_PDF_RENDERER_URL', url);
  props.setProperty('HUB_PDF_RENDERER_KEY', apiKey);
  return {
    ok: true,
    url: url,
    hasApiKey: Boolean(apiKey),
    message: 'Saved Cloud Run PDF Renderer settings.'
  };
}

function testPdfRendererHealth(urlOverride) {
  const cfg = getPdfRendererConfig_();
  const renderUrl = normalizePdfRendererUrl_(urlOverride || cfg.url);
  const healthUrl = renderUrl.replace(/\/render-pdf$/i, '') + '/health';

  const res = UrlFetchApp.fetch(healthUrl, {
    method: 'get',
    muteHttpExceptions: true
  });
  const code = res.getResponseCode();
  const body = res.getContentText() || '';
  if (code === 200 && body.toLowerCase().indexOf('ok') > -1) {
    return {
      ok: true,
      statusCode: code,
      healthUrl: healthUrl,
      message: 'PDF Renderer is online (HTTP 200 OK).'
    };
  }
  throw new Error('PDF Renderer health check failed (HTTP ' + code + '): ' + body.slice(0, 140));
}

/* ==================== GLOBAL TEST MODE ==================== */

function getTestMode_() {
  return PropertiesService.getUserProperties().getProperty('HUB_TEST_MODE') === 'true';
}

function setTestMode(enabled) {
  const isOn = Boolean(enabled);
  PropertiesService.getUserProperties().setProperty('HUB_TEST_MODE', isOn ? 'true' : 'false');
  return {
    ok: true,
    testMode: isOn,
    testEmail: HUB_TEST_EMAIL,
    message: isOn
      ? 'Test Mode ENABLED — all emails redirect to ' + HUB_TEST_EMAIL + ' and real teacher sharing is blocked.'
      : 'Test Mode DISABLED — live production mode active.'
  };
}

/**
 * Centralized email sender. Guarantees Global Test Mode cannot be bypassed.
 * When Test Mode is ON:
 *   - Redirects To to HUB_TEST_EMAIL (jack.kwok@ntk.edu.hk)
 *   - Clears CC / BCC
 *   - Prefixes subject with "[TEST] "
 *   - Prepends an amber banner showing original intended To & CC
 */
function sendHubEmail_(mailOptions) {
  const isTest = getTestMode_();
  const opts = Object.assign({}, mailOptions);

  if (isTest) {
    const origTo = String(opts.to || '').trim() || '(None)';
    const origCc = String(opts.cc || '').trim() || '(None)';
    const origBcc = String(opts.bcc || '').trim();
    const origSubj = String(opts.subject || '').trim();

    const banner = [
      '<div style="background:#FFFBEB;border:2px solid #F59E0B;border-radius:8px;padding:10px 14px;margin-bottom:14px;font-family:Arial,sans-serif;font-size:12.5px;color:#92400E;">',
      '<div style="font-weight:700;font-size:13px;margin-bottom:4px;">&#9888; TEST MODE EMAIL — Redirected to ' + escapeHtmlServer_(HUB_TEST_EMAIL) + '</div>',
      '<div><strong>Intended To:</strong> ' + escapeHtmlServer_(origTo) + '</div>',
      '<div><strong>Intended CC:</strong> ' + escapeHtmlServer_(origCc) + '</div>',
      origBcc ? '<div><strong>Intended BCC:</strong> ' + escapeHtmlServer_(origBcc) + '</div>' : '',
      '</div>'
    ].join('');

    opts.to = HUB_TEST_EMAIL;
    delete opts.cc;
    delete opts.bcc;
    opts.subject = origSubj.indexOf('[TEST]') === 0 ? origSubj : ('[TEST] ' + origSubj);

    if (opts.htmlBody) {
      opts.htmlBody = banner + opts.htmlBody;
    } else {
      opts.htmlBody = banner + '<div style="font-family:Arial,sans-serif;white-space:pre-wrap;">' + escapeHtmlServer_(opts.body || '') + '</div>';
    }
  }

  MailApp.sendEmail(opts);
  return { ok: true, isTest: isTest };
}

/**
 * Centralized spreadsheet editor sharing guard.
 * When Test Mode is ON, prevents real teachers from being added as editors.
 */
function shareHubSpreadsheet_(spreadsheet, editorEmails) {
  const isTest = getTestMode_();
  const unique = [];
  const seen = {};
  (editorEmails || []).forEach((e) => {
    const clean = String(e || '').trim().toLowerCase();
    if (clean && clean.includes('@') && !seen[clean]) {
      seen[clean] = true;
      unique.push(clean);
    }
  });

  if (isTest) {
    return {
      ok: true,
      isTest: true,
      shared: [],
      intendedEditors: unique,
      errors: []
    };
  }

  const shared = [];
  const errors = [];
  unique.forEach((email) => {
    try {
      spreadsheet.addEditor(email);
      shared.push(email);
    } catch (err) {
      errors.push({ email: email, error: err.message || 'Unable to add editor' });
    }
  });

  return {
    ok: true,
    isTest: false,
    shared: shared,
    intendedEditors: unique,
    errors: errors
  };
}

/* ==================== STAFF DIRECTORY ==================== */

function getStaffDirectoryStore_() {
  const props = PropertiesService.getUserProperties();
  const raw = props.getProperty('HUB_STAFF_DIRECTORY');
  if (raw) {
    try {
      const parsed = JSON.parse(raw);
      if (Array.isArray(parsed) && parsed.length > 0) return parsed;
    } catch (e) {}
  }

  // First-time seed + auto-migrate any custom links/teachers from legacy DROPPED_EMAIL_TEACHERS_LIST
  const seeded = JSON.parse(JSON.stringify(HUB_DEFAULT_STAFF));
  const legacyRaw = props.getProperty('DROPPED_EMAIL_TEACHERS_LIST');
  if (legacyRaw) {
    try {
      const legacy = JSON.parse(legacyRaw);
      if (Array.isArray(legacy)) {
        const byEmail = {};
        seeded.forEach((s) => {
          if (s.email) byEmail[s.email.toLowerCase()] = s;
        });
        legacy.forEach((t, idx) => {
          const em = String(t.email || '').trim().toLowerCase();
          const link = String(t.link || '').trim();
          const name = String(t.name || '').trim();
          if (em && byEmail[em]) {
            if (link) byEmail[em].link = link;
          } else if (name) {
            seeded.push({
              id: 'st_migrated_' + idx + '_' + new Date().getTime(),
              fullName: name,
              firstName: name.split(/\s+/)[0] || name,
              email: em,
              group: 'Teachers',
              link: link
            });
          }
        });
      }
    } catch (e) {}
  }

  props.setProperty('HUB_STAFF_DIRECTORY', JSON.stringify(seeded));
  return seeded;
}

function saveStaffDirectoryStore_(list) {
  PropertiesService.getUserProperties().setProperty('HUB_STAFF_DIRECTORY', JSON.stringify(list));
}

/**
 * Returns Teachers from Staff Directory in legacy-compatible shape for Tabs 1, 3, 4, 5, 6.
 */
function getTeachersFromDirectory_() {
  return getStaffDirectoryStore_()
    .filter((s) => s.group === 'Teachers')
    .map((s) => ({
      id: s.id,
      name: s.firstName || (s.fullName ? s.fullName.split(/\s+/)[0] : ''),
      fullName: s.fullName || s.firstName || '',
      email: s.email || '',
      link: s.link || ''
    }));
}

/**
 * Resolves a teacher/staff full name (e.g. "Leo Lei", "Leo Quaintmere", "Vincent Wong") to email.
 */
function resolveStaffEmail_(nameOrEmail, staffList) {
  const list = Array.isArray(staffList) ? staffList : getStaffDirectoryStore_();
  const raw = String(nameOrEmail || '').trim().toLowerCase();
  if (!raw) return '';
  if (raw.includes('@')) return raw;

  // 1. Exact fullName match
  for (let i = 0; i < list.length; i++) {
    const fn = String(list[i].fullName || '').trim().toLowerCase();
    if (fn && fn === raw && list[i].email) return list[i].email.trim().toLowerCase();
  }

  // 2. Exact email prefix match (e.g. "leo.lei")
  const dotName = raw.replace(/\s+/g, '.');
  for (let i = 0; i < list.length; i++) {
    const em = String(list[i].email || '').trim().toLowerCase();
    if (!em) continue;
    if (em.split('@')[0] === dotName) return em;
  }

  // 3. All tokens contained in fullName or email prefix
  const parts = raw.split(/\s+/).filter(Boolean);
  if (parts.length >= 2) {
    for (let i = 0; i < list.length; i++) {
      const em = String(list[i].email || '').trim().toLowerCase();
      const fn = String(list[i].fullName || '').trim().toLowerCase();
      if (!em) continue;
      const prefix = em.split('@')[0];
      if (parts.every((p) => fn.includes(p) || prefix.includes(p))) return em;
    }
  }

  // 4. Unique firstName match (won't falsely match ambiguous names like "Leo")
  const firstMatches = list.filter((s) => {
    const first = String(s.firstName || s.name || '').trim().toLowerCase();
    return first && (raw === first || raw.startsWith(first + ' ')) && s.email;
  });
  if (firstMatches.length === 1) {
    return String(firstMatches[0].email).trim().toLowerCase();
  }

  return '';
}

function saveStaffMember(payload) {
  const fullName = String(payload.fullName || '').trim();
  const email = String(payload.email || '').trim().toLowerCase();
  const group = String(payload.group || 'Teachers').trim();
  const link = String(payload.link || '').trim();
  const firstName = String(payload.firstName || '').trim() || (fullName.split(/\s+/)[0] || fullName);

  if (!fullName) throw new Error('Please enter a full name.');
  if (email && !email.includes('@')) throw new Error('Please enter a valid email address.');

  const list = getStaffDirectoryStore_();
  const id = String(payload.id || '').trim() || ('st_' + new Date().getTime() + '_' + Math.floor(Math.random() * 1000));

  const dup = list.some((s) => s.id !== id && email && s.email && s.email.toLowerCase() === email);
  if (dup) throw new Error('Another staff member with this email already exists.');

  const record = {
    id: id,
    fullName: fullName,
    firstName: firstName,
    email: email,
    group: group,
    link: link
  };

  const idx = list.findIndex((s) => s.id === id);
  if (idx > -1) list[idx] = record;
  else list.push(record);

  saveStaffDirectoryStore_(list);
  return {
    ok: true,
    staff: list,
    teachers: getTeachersFromDirectory_(),
    message: 'Saved ' + fullName + '.'
  };
}

function deleteStaffMember(id) {
  const targetId = String(id || '').trim();
  if (!targetId) throw new Error('Missing staff member ID.');
  const list = getStaffDirectoryStore_().filter((s) => s.id !== targetId);
  saveStaffDirectoryStore_(list);
  return {
    ok: true,
    staff: list,
    teachers: getTeachersFromDirectory_(),
    message: 'Staff member removed.'
  };
}

function resetStaffDirectoryDefaults() {
  const seeded = JSON.parse(JSON.stringify(HUB_DEFAULT_STAFF));
  saveStaffDirectoryStore_(seeded);
  return {
    ok: true,
    staff: seeded,
    teachers: getTeachersFromDirectory_(),
    message: 'Staff Directory reset to defaults.'
  };
}

/* ==================== TAB PREFERENCES ==================== */

function getTabPrefsStore_() {
  const props = PropertiesService.getUserProperties();
  const raw = props.getProperty('HUB_TAB_PREFS');
  const defaults = JSON.parse(JSON.stringify(HUB_DEFAULT_TABS));
  if (!raw) return defaults;

  try {
    const saved = JSON.parse(raw);
    if (!Array.isArray(saved) || saved.length === 0) return defaults;

    const defaultById = {};
    defaults.forEach((d) => { defaultById[d.id] = d; });

    const merged = [];
    const seen = {};
    saved.forEach((item) => {
      if (item && item.id && defaultById[item.id] && !seen[item.id]) {
        seen[item.id] = true;
        merged.push({
          id: item.id,
          num: defaultById[item.id].num,
          icon: defaultById[item.id].icon,
          label: String(item.label || defaultById[item.id].label).trim() || defaultById[item.id].label
        });
      }
    });

    // Append any newly introduced tabs not yet in saved prefs
    defaults.forEach((d) => {
      if (!seen[d.id]) merged.push(d);
    });
    return merged;
  } catch (e) {
    return defaults;
  }
}

function saveTabPrefs(prefsList) {
  if (!Array.isArray(prefsList) || prefsList.length === 0) {
    throw new Error('Invalid tab preferences.');
  }
  const defaultById = {};
  HUB_DEFAULT_TABS.forEach((d) => { defaultById[d.id] = d; });

  const clean = [];
  const seen = {};
  prefsList.forEach((item) => {
    if (item && item.id && defaultById[item.id] && !seen[item.id]) {
      seen[item.id] = true;
      clean.push({
        id: item.id,
        num: defaultById[item.id].num,
        icon: defaultById[item.id].icon,
        label: String(item.label || defaultById[item.id].label).trim() || defaultById[item.id].label
      });
    }
  });
  HUB_DEFAULT_TABS.forEach((d) => {
    if (!seen[d.id]) clean.push(d);
  });

  PropertiesService.getUserProperties().setProperty('HUB_TAB_PREFS', JSON.stringify(clean));
  return { ok: true, tabPrefs: clean, message: 'Sidebar tab names & order saved.' };
}

function resetTabPrefs() {
  PropertiesService.getUserProperties().deleteProperty('HUB_TAB_PREFS');
  const defaults = JSON.parse(JSON.stringify(HUB_DEFAULT_TABS));
  return { ok: true, tabPrefs: defaults, message: 'Sidebar tabs reset to defaults.' };
}

/* ==================== UNIFIED SETTINGS BOOTSTRAP ==================== */

function getHubSettings() {
  const pdfCfg = getPdfRendererConfig_();
  return {
    ok: true,
    testMode: getTestMode_(),
    testEmail: HUB_TEST_EMAIL,
    materialsFolderUrl: getMaterialsFolderUrl_(),
    recommendationsFolderUrl: getRecommendationsFolderUrl_(),
    pdfRendererUrl: pdfCfg.url,
    pdfRendererKey: pdfCfg.apiKey,
    hasPdfRendererKey: pdfCfg.hasApiKey,
    staff: getStaffDirectoryStore_(),
    teachers: getTeachersFromDirectory_(),
    tabPrefs: getTabPrefsStore_()
  };
}

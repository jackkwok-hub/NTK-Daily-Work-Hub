/**
 * NTK Daily Work Hub - Standalone Backend (Script 1: Dropped Student Email Automator)
 */
const DEFAULT_TEACHERS = [
  { email: 'christine.qi@ntk.edu.hk', name: 'Christine', link: 'https://docs.google.com/spreadsheets/d/1A3e-w-6MK8slH5VT_x-zEDd8aLbXUk6uwsM-cMutw1Y/edit?gid=0#gid=0' },
  { email: 'cici.yan@ntk.edu.hk', name: 'Cici', link: 'https://docs.google.com/spreadsheets/d/1JSONDZpIWEddVlDsQt_rm5XBbpKffff_6UxJZ0y8Zws/edit?gid=0#gid=0' },
  { email: 'edward.li@ntk.edu.hk', name: 'Edward', link: 'https://docs.google.com/spreadsheets/d/1BxrKZzjLC5pWk55ULKQ1Ep43V-dzRIjB6NrFu0YJOLc/edit?gid=0#gid=0' },
  { email: 'eric.wu@ntk.edu.hk', name: 'Eric', link: 'https://docs.google.com/spreadsheets/d/17k5ViZyjE-SDYWjMcUWoalI5SwcQrMljXATKRc3he4M/edit?gid=0#gid=0' },
  { email: 'grace.jefferd@ntk.edu.hk', name: 'Grace', link: 'https://docs.google.com/spreadsheets/d/11EzRh8svG8CDS9kBI9wrtVE6mKzVvSSHtnNci_fuUfQ/edit?gid=0#gid=0' },
  { email: 'hellen.suhadi@ntk.edu.hk', name: 'Hellen', link: 'https://docs.google.com/spreadsheets/d/1DtvBKESf_4wr3uKnEBotu6cS7ZA82LcWoZ_j19dr1q0/edit?gid=0#gid=0' },
  { email: 'jack.kwok@ntk.edu.hk', name: 'Jack', link: 'https://docs.google.com/spreadsheets/d/1Ec1qo2ldOtl4y6hMpeFhpBM5fnQGTgojuZImuFyqgHI/edit?gid=0#gid=0' },
  { email: 'jaime.glinoga@ntk.edu.hk', name: 'Jaime', link: 'https://docs.google.com/spreadsheets/d/12bBWgtgy0CJefd5lFEh2j9_KZ37LI_5nsM5-yjreapY/edit' },
  { email: 'kenny.lau@ntk.edu.hk', name: 'Kenny', link: 'https://docs.google.com/spreadsheets/d/1GWenw__5Zzi4QgMezxNgYeSuB4h9R1IBKPh7bHni1bo/edit?gid=0#gid=0' },
  { email: 'leo.lei@ntk.edu.hk', name: 'Leo', link: 'https://docs.google.com/spreadsheets/d/14LxzaevN8qaIfYahsn6dmWYN-mbLkJRIF7-gGUEIGWo/edit?usp=drive_web&ouid=114923598367461367925' },
  { email: 'leo.quaintmere@ntk.edu.hk', name: 'Leo', link: 'https://docs.google.com/spreadsheets/d/15j9e4v2AJRueHZMfeFBWEsgWkGkiQv46p8BLz5AI_G8/edit' },
  { email: 'lorraine.chan@ntk.edu.hk', name: 'Lorraine', link: 'https://docs.google.com/spreadsheets/d/1JuWLHY58hZnqP0Mt1C0I_VRyWXlgvjNkY9GlMHxjh5U/edit?usp=drive_web&ouid=114923598367461367925' },
  { email: 'lucas.fan@ntk.edu.hk', name: 'Lucas', link: 'https://docs.google.com/spreadsheets/d/1JJhtDA3QbW2zyC8eiiETotjCxGq3FUOFcLrHefXsltc/edit?usp=drive_web&ouid=114923598367461367925' },
  { email: 'nicholas.hui@ntk.edu.hk', name: 'Nicholas', link: 'https://docs.google.com/spreadsheets/d/1NYJ8ImKvKOFfUYFDL7Pc2HjWwEXSIPwpdrBxUH9iYD8/edit?gid=0#gid=0' },
  { email: 'rachel.lui@ntk.edu.hk', name: 'Rachel', link: 'https://docs.google.com/spreadsheets/d/16iNky5kybHP5abVW3w2oRiR75YDv01ajLrAP_H8RVIw/edit?usp=drive_web&ouid=114923598367461367925' },
  { email: 'ryon.chan@ntk.edu.hk', name: 'Ryon', link: 'https://docs.google.com/spreadsheets/d/1NgjQrovtIHCDWINHvna4peftOKO_3-JU7MCm7mswf6E/edit?usp=drive_web&ouid=114923598367461367925' },
  { email: 'vincent.wong@ntk.edu.hk', name: 'Vincent', link: 'https://docs.google.com/spreadsheets/d/1OM5RWo9tIF6F3SJARIVGZ4xaRGJeI5eZCBAZQXSm-Ko/edit?usp=drive_web&ouid=114923598367461367925' },
  { email: 'martin.li@ntk.edu.hk', name: 'Martin', link: 'https://docs.google.com/spreadsheets/d/1Aho9wao3xZkW8Nq7kP3avDmOBUmsHCPlXtHjgnvPNwc/edit?gid=0#gid=0' }
];

const DEFAULT_CONFIG = {
  ccList: 'jack.kwok@ntk.edu.hk',
  reportMonth: '2026 Nov',
  deadlineIso: '2026-12-07',
  subjectTemplate: 'Dropped students in {Month}',
  bodyTemplate: [
    'Hi {Name},',
    '',
    "Here is the list of students who dropped this month. Could you please provide the possible drop reason and add comments on their class performance in the 'Comments from Academic' column by {Deadline}?",
    '',
    'Reason for dropping (Options: Finished test/exam, Boarding school student, Substitute lesson, IA/EE, One-off lessons for school test/exam, Intensive course, or Others)',
    '',
    'If it is a substitute lesson, please indicate who you are substituting for(e.g. sub for Jack IB1H chem course)',
    '',
    'Thank you!',
    '',
    '{Link}'
  ].join('\n')
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('NTK Daily Work Hub')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getTeachersStore_() {
  return getTeachersFromDirectory_();
}

function saveTeachersStore_(list) {
  // Legacy shim: kept only for backwards compatibility if called directly
  PropertiesService.getUserProperties().setProperty('DROPPED_EMAIL_TEACHERS_LIST', JSON.stringify(list));
}

function getStatusStore_() {
  const raw = PropertiesService.getUserProperties().getProperty('DROPPED_EMAIL_STATUS_LOG');
  if (!raw) return {};
  try {
    return JSON.parse(raw);
  } catch (e) {
    return {};
  }
}

function saveStatusStore_(store) {
  PropertiesService.getUserProperties().setProperty('DROPPED_EMAIL_STATUS_LOG', JSON.stringify(store));
}

function getSavedTemplateConfig_() {
  const raw = PropertiesService.getUserProperties().getProperty('DROPPED_EMAIL_TEMPLATE_CFG');
  if (!raw) return DEFAULT_CONFIG;
  try {
    return Object.assign({}, DEFAULT_CONFIG, JSON.parse(raw));
  } catch (e) {
    return DEFAULT_CONFIG;
  }
}

function getInitialData() {
  return {
    ok: true,
    config: getSavedTemplateConfig_(),
    teachers: getTeachersStore_(),
    statusByMonth: getStatusStore_()
  };
}

function addTeacher(payload) {
  const res = addSharedTeacher(payload);
  return { ok: true, teachers: res.teachers, message: res.message };
}

function removeTeacher(emailToRemove) {
  const res = removeSharedTeacher({ email: emailToRemove });
  return { ok: true, teachers: res.teachers, message: res.message };
}

function saveTemplateConfig(payload) {
  const nextCfg = {
    ccList: String(payload.ccList || '').trim(),
    reportMonth: String(payload.reportMonth || DEFAULT_CONFIG.reportMonth).trim(),
    deadlineIso: String(payload.deadlineIso || DEFAULT_CONFIG.deadlineIso).trim(),
    subjectTemplate: String(payload.subjectTemplate || DEFAULT_CONFIG.subjectTemplate).trim(),
    bodyTemplate: String(payload.bodyTemplate || DEFAULT_CONFIG.bodyTemplate)
  };
  PropertiesService.getUserProperties().setProperty('DROPPED_EMAIL_TEMPLATE_CFG', JSON.stringify(nextCfg));
  return { ok: true, message: 'Template & date defaults saved.' };
}

function resetMonthStatuses(reportMonth) {
  const monthKey = String(reportMonth || '').trim();
  if (!monthKey) throw new Error('Missing report month.');
  const store = getStatusStore_();
  delete store[monthKey];
  saveStatusStore_(store);
  return { ok: true, statusByMonth: store };
}

function sendSelectedTeacherEmails(payload) {
  const selectedEmails = Array.isArray(payload.selectedEmails) ? payload.selectedEmails : [];
  if (selectedEmails.length === 0) {
    throw new Error('No teachers selected.');
  }

  const reportMonth = String(payload.reportMonth || DEFAULT_CONFIG.reportMonth).trim();
  const deadlineText = String(payload.deadlineText || 'Monday, Dec 7').trim();
  const ccList = String(payload.ccList || '').trim();
  const subjectTemplate = String(payload.subjectTemplate || DEFAULT_CONFIG.subjectTemplate).trim();
  const bodyTemplate = String(payload.bodyTemplate || DEFAULT_CONFIG.bodyTemplate);

  const finalSubject = subjectTemplate.replace(/{Month}/g, reportMonth);
  if (!finalSubject) {
    throw new Error('Email subject cannot be empty.');
  }

  const teacherList = getTeachersStore_();
  const teacherMap = {};
  teacherList.forEach((t) => {
    teacherMap[t.email.toLowerCase()] = t;
  });

  const tz = Session.getScriptTimeZone() || 'Asia/Hong_Kong';
  const timestamp = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm');

  const store = getStatusStore_();
  if (!store[reportMonth]) store[reportMonth] = {};

  const isTestMode = getTestMode_();
  let sentCount = 0;
  let skippedCount = 0;
  const results = [];

  selectedEmails.forEach((emailKey) => {
    const teacher = teacherMap[String(emailKey || '').toLowerCase()];
    if (!teacher) return;

    if (teacher.email && teacher.link) {
      const htmlLink = `<a href="${teacher.link}" style="color: #A60B2B; font-weight: bold;">Open Your Dropped Student List</a>`;
      const htmlDeadline = `<strong><u>${deadlineText}</u></strong>`;

      let personalizedBody = bodyTemplate
        .replace(/{Name}/g, teacher.name)
        .replace(/{Month}/g, reportMonth)
        .replace(/{Deadline}\?/g, `<strong><u>${deadlineText}?</u></strong>`)
        .replace(/{Deadline}/g, htmlDeadline)
        .replace(/{Link}/g, htmlLink);

      const mailOptions = {
        to: teacher.email,
        subject: finalSubject,
        htmlBody: `<div style="font-family: Arial, sans-serif; line-height: 1.6; font-size: 14px; color: #1f2937;">
                    ${personalizedBody.replace(/\n/g, '<br>')}
                  </div>`
      };
      if (ccList) mailOptions.cc = ccList;

      try {
        const sendRes = sendHubEmail_(mailOptions);
        const statusText = sendRes.isTest ? `Test Sent: ${timestamp}` : `Sent: ${timestamp}`;
        if (!sendRes.isTest) {
          store[reportMonth][teacher.email.toLowerCase()] = statusText;
        }
        sentCount++;
        results.push({ email: teacher.email, name: teacher.name, status: statusText, ok: true, isTest: sendRes.isTest });
      } catch (err) {
        skippedCount++;
        results.push({ email: teacher.email, name: teacher.name, status: 'Error: ' + (err.message || 'Send failed'), ok: false, isTest: isTestMode });
      }
    } else {
      const statusText = 'Skipped: Missing Email or Link';
      if (!isTestMode) {
        store[reportMonth][teacher.email.toLowerCase()] = statusText;
      }
      skippedCount++;
      results.push({ email: teacher.email, name: teacher.name, status: statusText, ok: false, isTest: isTestMode });
    }
  });

  if (!isTestMode) {
    saveStatusStore_(store);
  }

  return {
    ok: true,
    isTest: isTestMode,
    sentCount: sentCount,
    skippedCount: skippedCount,
    results: results,
    statusByMonth: store
  };
}
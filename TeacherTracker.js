/**
 * NTK Daily Work Hub - Tab 4: Teacher Remarks & Review History
 * Syncs with the shared teacher list (DROPPED_EMAIL_TEACHERS_LIST).
 */

function getTeacherTrackerData() {
  const props = PropertiesService.getUserProperties();
  let working = { title: '', updatedAt: '', entries: {} };
  const rawWorking = props.getProperty('TT_WORKING_DRAFT');
  if (rawWorking) {
    try { working = JSON.parse(rawWorking); } catch (e) {}
  }

  let historyIndex = [];
  const rawIndex = props.getProperty('TT_SNAP_INDEX');
  if (rawIndex) {
    try { historyIndex = JSON.parse(rawIndex); } catch (e) {}
  }

  return {
    ok: true,
    teachers: getTeachersStore_(),
    working: working,
    history: Array.isArray(historyIndex) ? historyIndex : []
  };
}

function saveTeacherTrackerDraft(payload) {
  const props = PropertiesService.getUserProperties();
  const tz = Session.getScriptTimeZone() || 'Asia/Hong_Kong';
  const nowStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm');

  const working = {
    title: String(payload.title || '').trim(),
    updatedAt: nowStr,
    entries: payload.entries || {}
  };

  props.setProperty('TT_WORKING_DRAFT', JSON.stringify(working));
  return { ok: true, updatedAt: nowStr, message: 'Working draft saved.' };
}

function saveTeacherTrackerSnapshot(payload) {
  const props = PropertiesService.getUserProperties();
  const tz = Session.getScriptTimeZone() || 'Asia/Hong_Kong';
  const nowStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm');

  const title = String(payload.title || '').trim() || ('Teacher Review — ' + nowStr);
  const rows = Array.isArray(payload.rows) ? payload.rows : [];
  const resetAfterSave = Boolean(payload.resetAfterSave);

  const snapId = 'TT_SNAP_' + new Date().getTime();
  const doneCount = rows.filter((r) => Boolean(r.done)).length;
  const remarkedCount = rows.filter((r) => String(r.remark || '').trim() !== '').length;

  const snapshot = {
    id: snapId,
    title: title,
    savedAt: nowStr,
    doneCount: doneCount,
    remarkedCount: remarkedCount,
    totalCount: rows.length,
    rows: rows
  };

  props.setProperty(snapId, JSON.stringify(snapshot));

  let historyIndex = [];
  const rawIndex = props.getProperty('TT_SNAP_INDEX');
  if (rawIndex) {
    try { historyIndex = JSON.parse(rawIndex); } catch (e) {}
  }
  if (!Array.isArray(historyIndex)) historyIndex = [];

  historyIndex.unshift({
    id: snapId,
    title: title,
    savedAt: nowStr,
    doneCount: doneCount,
    remarkedCount: remarkedCount,
    totalCount: rows.length
  });

  props.setProperty('TT_SNAP_INDEX', JSON.stringify(historyIndex));

  if (resetAfterSave) {
    props.setProperty('TT_WORKING_DRAFT', JSON.stringify({ title: '', updatedAt: nowStr, entries: {} }));
  }

  return {
    ok: true,
    snapshot: snapshot,
    history: historyIndex,
    message: 'Saved "' + title + '" to Review History.'
  };
}

function getTeacherTrackerSnapshot(snapId) {
  const props = PropertiesService.getUserProperties();
  const raw = props.getProperty(String(snapId || ''));
  if (!raw) throw new Error('Saved review not found.');
  return { ok: true, snapshot: JSON.parse(raw) };
}

function deleteTeacherTrackerSnapshot(snapId) {
  const id = String(snapId || '');
  const props = PropertiesService.getUserProperties();
  props.deleteProperty(id);

  let historyIndex = [];
  const rawIndex = props.getProperty('TT_SNAP_INDEX');
  if (rawIndex) {
    try { historyIndex = JSON.parse(rawIndex); } catch (e) {}
  }
  historyIndex = (Array.isArray(historyIndex) ? historyIndex : []).filter((h) => h.id !== id);
  props.setProperty('TT_SNAP_INDEX', JSON.stringify(historyIndex));

  return { ok: true, history: historyIndex, message: 'Saved review deleted.' };
}
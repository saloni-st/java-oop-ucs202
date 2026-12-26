/**
 * UCS202 synthetic course record demo. Use a separate copy for real learners,
 * after institutional privacy approval. Never auto-email or penalize a student.
 * Roster columns: A ID, B Name, C Present, D Total, E Attendance %, F Marks, G Flag.
 * Sessions columns: A Date, B ID, C Present, D Reflection, E Confidence, F Action.
 */
const ATTENDANCE_THRESHOLD = 0.75;

function refreshCourseRecords() {
  const ss = SpreadsheetApp.getActive();
  const roster = ss.getSheetByName('Roster');
  const sessions = ss.getSheetByName('Sessions');
  if (!roster || !sessions) throw new Error('Create Roster and Sessions tabs first.');
  const rosterValues = roster.getDataRange().getValues();
  const sessionValues = sessions.getDataRange().getValues();
  if (rosterValues.length < 2) return;

  // Each learner should have one TRUE/FALSE record per scheduled session.
  const counts = new Map();
  for (let i = 1; i < sessionValues.length; i++) {
    const id = String(sessionValues[i][1] || '').trim();
    if (!id) continue;
    const entry = counts.get(id) || { present: 0, total: 0 };
    entry.total++;
    const mark = sessionValues[i][2];
    if (mark === true || String(mark).trim().toLowerCase() === 'true') entry.present++;
    counts.set(id, entry);
  }

  const metrics = [];
  const flags = [];
  for (let i = 1; i < rosterValues.length; i++) {
    const id = String(rosterValues[i][0] || '').trim();
    const entry = counts.get(id) || { present: 0, total: 0 };
    const pct = entry.total ? entry.present / entry.total : 0;
    metrics.push([entry.present, entry.total, pct]); // C:E only; leave marks in F untouched.
    flags.push([entry.total === 0 ? 'NO DATA' : (pct < ATTENDANCE_THRESHOLD ? 'REVIEW' : 'OK')]);
  }
  roster.getRange(2, 3, metrics.length, 3).setValues(metrics);
  roster.getRange(2, 5, metrics.length, 1).setNumberFormat('0%');
  const flagRange = roster.getRange(2, 7, flags.length, 1);
  flagRange.setValues(flags);
  flagRange.setBackgrounds(flags.map(([flag]) => [flag === 'REVIEW' ? '#fce8e6' : '#e6f4ea']));
}

/** Optional trigger. Keep manual runs during demo; enable only after approval. */
function createDailyRefreshTrigger() {
  ScriptApp.newTrigger('refreshCourseRecords').timeBased().everyDays(1).atHour(17).create();
}

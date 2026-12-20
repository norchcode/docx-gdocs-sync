/**
 * Docx → Google Docs Sync
 * -----------------------
 * One-way sync: the .docx file is the source of truth. Whenever a .docx in
 * Drive changes, its paired Google Doc is overwritten IN PLACE (same file ID,
 * same link, same sharing; each sync shows up in File → Version history).
 *
 * Sources of .docx files:
 *   1. A "watch folder": every .docx dropped there gets its own Google Doc.
 *   2. Manual pairs: any .docx in Drive ↔ any existing Google Doc.
 *   3. Upload from the web app: a local .docx replaces the source file and syncs.
 *
 * Requires the Drive advanced service (v3), declared in appsscript.json.
 */

const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
const GDOC_MIME = 'application/vnd.google-apps.document';
const FOLDER_MIME = 'application/vnd.google-apps.folder';
const PAIR_PREFIX = 'pair:';
const HIST_PREFIX = 'hist:';
const HISTORY_LIMIT = 15;
const TIME_BUDGET_MS = 5 * 60 * 1000;      // Apps Script stops at 6 min
const EDIT_TOLERANCE_MS = 5000;            // ignore tiny modifiedTime drift
const VALID_INTERVALS = [1, 5, 10, 15, 30];

const DEFAULT_SETTINGS = {
  watchFolderId: '',
  targetFolderId: '',
  conflictPolicy: 'backup',   // 'backup' | 'overwrite' | 'skip'
  syncTitle: true,            // rename the Google Doc to match the .docx name
  emailOnIssue: true
};

/* ------------------------------------------------------------------ */
/* Setup + web app                                                     */
/* ------------------------------------------------------------------ */

/**
 * Run once from the editor to grant permissions and start a 5-minute trigger.
 * Keep this as the FIRST function in the file: the editor's Run button runs
 * the first function by default.
 */
function setup() {
  setTrigger(true, 5);
  Logger.log('Setup done. Deploy as a web app to open the dashboard.');
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Docx Sync')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* ------------------------------------------------------------------ */
/* State helpers                                                       */
/* ------------------------------------------------------------------ */

function props_() { return PropertiesService.getScriptProperties(); }

function getSettings_() {
  const raw = props_().getProperty('settings');
  return Object.assign({}, DEFAULT_SETTINGS, raw ? JSON.parse(raw) : {});
}

function getPairs_() {
  const all = props_().getProperties();
  return Object.keys(all)
    .filter(k => k.indexOf(PAIR_PREFIX) === 0)
    .map(k => JSON.parse(all[k]))
    .sort((a, b) => (a.docxName || '').localeCompare(b.docxName || ''));
}

function getPair_(id) {
  const raw = props_().getProperty(PAIR_PREFIX + id);
  if (!raw) throw new Error('Pair not found. It may have been removed.');
  return JSON.parse(raw);
}

function savePair_(pair) { props_().setProperty(PAIR_PREFIX + pair.id, JSON.stringify(pair)); }

function addHistory_(pairId, entry) {
  const key = HIST_PREFIX + pairId;
  const list = JSON.parse(props_().getProperty(key) || '[]');
  list.unshift(Object.assign({ at: new Date().toISOString() }, entry));
  props_().setProperty(key, JSON.stringify(list.slice(0, HISTORY_LIMIT)));
}

function triggerInfo_() {
  const t = ScriptApp.getProjectTriggers().filter(x => x.getHandlerFunction() === 'runSync');
  const minutes = Number(props_().getProperty('intervalMin') || 5);
  return { enabled: t.length > 0, minutes: minutes };
}

/** Accepts a Drive/Docs URL or a bare ID and returns the ID. */
function parseId_(ref) {
  if (!ref) return '';
  ref = String(ref).trim();
  const m = ref.match(/\/d\/([-\w]{20,})/) ||
            ref.match(/\/folders\/([-\w]{20,})/) ||
            ref.match(/[?&]id=([-\w]{20,})/) ||
            ref.match(/^([-\w]{20,})$/);
  if (!m) throw new Error('That does not look like a Google Drive link or file ID: ' + ref);
  return m[1];
}

function getMeta_(id, fields) {
  try {
    return Drive.Files.get(id, { fields: fields, supportsAllDrives: true });
  } catch (e) {
    if (/not ?found|404/i.test(String(e))) return null;
    throw e;
  }
}

function baseName_(name) { return String(name || 'Untitled').replace(/\.docx$/i, ''); }

function stamp_() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
}

function docUrl_(id) { return 'https://docs.google.com/document/d/' + id + '/edit'; }
function fileUrl_(id) { return 'https://drive.google.com/file/d/' + id + '/view'; }

/* ------------------------------------------------------------------ */
/* API used by the web app (google.script.run)                         */
/* ------------------------------------------------------------------ */

function getState() {
  const settings = getSettings_();
  const folderName = id => {
    if (!id) return '';
    const f = getMeta_(id, 'name');
    return f ? f.name : '(folder not found)';
  };
  return {
    settings: settings,
    watchFolderName: folderName(settings.watchFolderId),
    targetFolderName: folderName(settings.targetFolderId),
    pairs: getPairs_().map(p => Object.assign({}, p, {
      docxUrl: fileUrl_(p.docxId),
      docUrl: p.docId ? docUrl_(p.docId) : ''
    })),
    lastRun: JSON.parse(props_().getProperty('lastRun') || 'null'),
    trigger: triggerInfo_()
  };
}

function saveSettings(input) {
  const s = getSettings_();
  s.watchFolderId = input.watchFolder ? parseId_(input.watchFolder) : '';
  s.targetFolderId = input.targetFolder ? parseId_(input.targetFolder) : '';
  [s.watchFolderId, s.targetFolderId].forEach(id => {
    if (!id) return;
    const f = getMeta_(id, 'id,mimeType');
    if (!f || f.mimeType !== FOLDER_MIME) throw new Error('Not a folder you can open: ' + id);
  });
  if (['backup', 'overwrite', 'skip'].indexOf(input.conflictPolicy) >= 0) s.conflictPolicy = input.conflictPolicy;
  s.syncTitle = !!input.syncTitle;
  s.emailOnIssue = !!input.emailOnIssue;
  props_().setProperty('settings', JSON.stringify(s));
  return getState();
}

function setTrigger(enabled, minutes) {
  minutes = Number(minutes) || 5;
  if (VALID_INTERVALS.indexOf(minutes) < 0) minutes = 5;
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'runSync')
    .forEach(t => ScriptApp.deleteTrigger(t));
  if (enabled) ScriptApp.newTrigger('runSync').timeBased().everyMinutes(minutes).create();
  props_().setProperty('intervalMin', String(minutes));
  return getState();
}

/** docxRef required; docRef optional (blank = create a new Google Doc). */
function addPair(docxRef, docRef, folderRef) {
  const docxId = parseId_(docxRef);
  const docx = getMeta_(docxId, 'id,name,mimeType,parents,trashed');
  if (!docx || docx.trashed) throw new Error('Could not open that .docx file.');
  if (docx.mimeType !== DOCX_MIME) {
    throw new Error('"' + docx.name + '" is not a .docx file (it is ' + docx.mimeType + ').');
  }
  const pairs = getPairs_();
  if (pairs.some(p => p.docxId === docxId)) throw new Error('"' + docx.name + '" is already paired.');

  let docId = '';
  if (docRef) {
    docId = parseId_(docRef);
    const doc = getMeta_(docId, 'id,mimeType,trashed');
    if (!doc || doc.trashed) throw new Error('Could not open that Google Doc.');
    if (doc.mimeType !== GDOC_MIME) throw new Error('The target must be a Google Doc.');
    if (pairs.some(p => p.docId === docId)) throw new Error('That Google Doc is already the target of another pair.');
  }

  const pair = newPair_(docx, docId, folderRef ? parseId_(folderRef) : '', 'manual');
  savePair_(pair);
  syncOne_(pair, { force: !!docId, reason: 'first sync' });
  return getState();
}

function removePair(id) {
  props_().deleteProperty(PAIR_PREFIX + id);
  props_().deleteProperty(HIST_PREFIX + id);
  return getState();
}

function getHistory(id) {
  return JSON.parse(props_().getProperty(HIST_PREFIX + id) || '[]');
}

function syncPairNow(id, force) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) throw new Error('Another sync is running. Try again in a minute.');
  try {
    syncOne_(getPair_(id), { force: !!force, reason: force ? 'forced from dashboard' : 'manual' });
  } finally { lock.releaseLock(); }
  return getState();
}

function runSyncNow() {
  runSync();
  return getState();
}

/**
 * Upload a local .docx (base64). If a pair with the same file name exists,
 * its source .docx in Drive is replaced and synced. Otherwise a new .docx is
 * stored in the watch folder (or target folder / My Drive) and paired.
 */
function uploadDocx(fileName, base64) {
  if (!/\.docx$/i.test(fileName)) throw new Error('Only .docx files can be uploaded.');
  const blob = Utilities.newBlob(Utilities.base64Decode(base64), DOCX_MIME, fileName);
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) throw new Error('Another sync is running. Try again in a minute.');
  try {
    const match = getPairs_().find(p => (p.docxName || '').toLowerCase() === fileName.toLowerCase());
    if (match) {
      Drive.Files.update({}, match.docxId, blob, { supportsAllDrives: true });
      syncOne_(getPair_(match.id), { force: false, reason: 'uploaded from dashboard' });
      return { state: getState(), message: 'Replaced "' + fileName + '" and synced its Google Doc.' };
    }
    const s = getSettings_();
    const folder = s.watchFolderId || s.targetFolderId;
    const created = Drive.Files.create(
      { name: fileName, parents: folder ? [folder] : undefined },
      blob,
      { supportsAllDrives: true, fields: 'id,name,mimeType,parents' }
    );
    const pair = newPair_(created, '', s.targetFolderId, s.watchFolderId ? 'watch' : 'manual');
    savePair_(pair);
    syncOne_(pair, { force: false, reason: 'uploaded from dashboard' });
    return { state: getState(), message: 'Saved "' + fileName + '" to Drive and created its Google Doc.' };
  } finally { lock.releaseLock(); }
}

/* ------------------------------------------------------------------ */
/* Sync engine                                                         */
/* ------------------------------------------------------------------ */

function newPair_(docx, docId, folderId, origin) {
  return {
    id: Utilities.getUuid().slice(0, 8),
    docxId: docx.id,
    docxName: docx.name,
    docId: docId || '',
    docTitle: '',
    folderId: folderId || '',
    origin: origin,
    lastDocxMd5: '',
    lastDocxModified: '',
    docModifiedAfterSync: '',
    lastSyncAt: '',
    status: 'pending',
    message: 'Waiting for first sync',
    notifiedKey: ''
  };
}

/** Entry point for the time-driven trigger. */
function runSync() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) return;  // a previous run is still going
  const started = Date.now();
  const summary = { at: new Date().toISOString(), synced: 0, created: 0, unchanged: 0, conflicts: 0, errors: 0, found: 0, durationMs: 0, partial: false };
  const issues = [];
  try {
    summary.found = scanWatchFolder_();
    const pairs = getPairs_();
    for (let i = 0; i < pairs.length; i++) {
      if (Date.now() - started > TIME_BUDGET_MS) { summary.partial = true; break; }
      const r = syncOne_(pairs[i], { force: false, reason: 'scheduled' });
      if (r.status === 'synced') summary.synced++;
      else if (r.status === 'created') summary.created++;
      else if (r.status === 'unchanged') summary.unchanged++;
      else if (r.status === 'conflict') summary.conflicts++;
      else if (r.status === 'error' || r.status === 'source_missing') summary.errors++;
      if (r.notify) issues.push(r.notify);
    }
  } catch (e) {
    summary.errors++;
    issues.push('Run failed: ' + e.message);
  } finally {
    summary.durationMs = Date.now() - started;
    props_().setProperty('lastRun', JSON.stringify(summary));
    lock.releaseLock();
  }
  if (issues.length && getSettings_().emailOnIssue) {
    try {
      MailApp.sendEmail(Session.getEffectiveUser().getEmail(),
        'Docx Sync: ' + issues.length + ' item(s) need attention',
        issues.join('\n\n') + '\n\nOpen the Docx Sync dashboard to review.');
    } catch (e) { console.warn('Email failed: ' + e.message); }
  }
}

/** Adds a pair for every .docx in the watch folder that has none yet. */
function scanWatchFolder_() {
  const s = getSettings_();
  if (!s.watchFolderId) return 0;
  const known = {};
  getPairs_().forEach(p => { known[p.docxId] = true; });
  let added = 0, pageToken;
  do {
    const res = Drive.Files.list({
      q: "'" + s.watchFolderId + "' in parents and mimeType = '" + DOCX_MIME + "' and trashed = false",
      fields: 'nextPageToken, files(id,name,mimeType,parents)',
      pageSize: 200,
      pageToken: pageToken,
      supportsAllDrives: true,
      includeItemsFromAllDrives: true
    });
    (res.files || []).forEach(f => {
      if (known[f.id]) return;
      savePair_(newPair_(f, '', s.targetFolderId || s.watchFolderId, 'watch'));
      added++;
    });
    pageToken = res.nextPageToken;
  } while (pageToken);
  return added;
}

/**
 * Sync one pair. Returns {status, notify?}.
 * status: created | synced | unchanged | conflict | source_missing | error
 */
function syncOne_(pair, opts) {
  const s = getSettings_();
  const now = new Date().toISOString();
  try {
    const docx = getMeta_(pair.docxId, 'id,name,md5Checksum,modifiedTime,trashed,parents');
    if (!docx || docx.trashed) {
      return finish_(pair, 'source_missing', 'The .docx file was deleted or moved to trash. The Google Doc was left as is.', {},
        'Source missing: ' + pair.docxName);
    }
    pair.docxName = docx.name;

    const blob = () => DriveApp.getFileById(docx.id).getBlob().setContentType(DOCX_MIME);
    const fields = 'id,name,modifiedTime,parents,trashed';

    // No target yet, or the target was deleted: create a new Google Doc from the .docx.
    let doc = pair.docId ? getMeta_(pair.docId, fields) : null;
    if (!doc || doc.trashed) {
      const lostTarget = !!pair.docId;
      const parent = pair.folderId || (docx.parents && docx.parents[0]);
      const created = Drive.Files.create(
        { name: baseName_(docx.name), mimeType: GDOC_MIME, parents: parent ? [parent] : undefined },
        blob(),
        { supportsAllDrives: true, fields: fields }
      );
      Object.assign(pair, {
        docId: created.id, docTitle: created.name,
        lastDocxMd5: docx.md5Checksum, lastDocxModified: docx.modifiedTime,
        docModifiedAfterSync: created.modifiedTime, lastSyncAt: now
      });
      const msg = lostTarget ? 'The old Google Doc was missing, so a new one was created.' : 'Created the Google Doc.';
      addHistory_(pair.id, { action: 'created', md5: docx.md5Checksum, message: msg });
      return finish_(pair, 'created', msg);
    }
    pair.docTitle = doc.name;

    const changed = docx.md5Checksum !== pair.lastDocxMd5;
    if (!changed && !opts.force) {
      if (pair.status === 'synced' || pair.status === 'created') return { status: 'unchanged' };
      return finish_(pair, 'synced', 'Up to date.');
    }

    // Was the Google Doc edited directly since our last write?
    const editedInGoogle = pair.docModifiedAfterSync &&
      Date.parse(doc.modifiedTime) - Date.parse(pair.docModifiedAfterSync) > EDIT_TOLERANCE_MS;

    let backup = null;
    if (editedInGoogle) {
      if (s.conflictPolicy === 'skip' && !opts.force) {
        const key = docx.md5Checksum + '|' + doc.modifiedTime;
        const alreadyTold = pair.notifiedKey === key;
        pair.notifiedKey = key;
        if (!alreadyTold) addHistory_(pair.id, { action: 'conflict-skipped', md5: docx.md5Checksum, message: 'Google Doc was edited directly; sync skipped.' });
        return finish_(pair, 'conflict',
          'The Google Doc was edited directly since the last sync. Sync skipped. Use "Force sync" to overwrite.', {},
          alreadyTold ? null : 'Conflict: "' + doc.name + '" was edited in Google Docs and "' + docx.name + '" changed too. Sync skipped.');
      }
      if (s.conflictPolicy === 'backup') {
        backup = Drive.Files.copy(
          { name: doc.name + ' (Google edits ' + stamp_() + ')', parents: doc.parents },
          doc.id,
          { supportsAllDrives: true, fields: 'id,name' }
        );
      }
    }

    // Overwrite the Google Doc in place with the converted .docx.
    const meta = { mimeType: GDOC_MIME };
    if (s.syncTitle) meta.name = baseName_(docx.name);
    const updated = Drive.Files.update(meta, doc.id, blob(), { supportsAllDrives: true, fields: 'id,name,modifiedTime' });

    Object.assign(pair, {
      docTitle: updated.name,
      lastDocxMd5: docx.md5Checksum, lastDocxModified: docx.modifiedTime,
      docModifiedAfterSync: updated.modifiedTime, lastSyncAt: now, notifiedKey: ''
    });
    let msg = 'Synced (' + opts.reason + ').';
    if (backup) msg = 'Synced. Direct Google edits were saved to "' + backup.name + '".';
    else if (editedInGoogle) msg = 'Synced. Direct Google edits were overwritten.';
    addHistory_(pair.id, {
      action: backup ? 'synced-with-backup' : (opts.force ? 'forced' : 'synced'),
      md5: docx.md5Checksum, message: msg,
      backupUrl: backup ? docUrl_(backup.id) : ''
    });
    return finish_(pair, 'synced', msg, {},
      backup ? 'Backup made: "' + doc.name + '" had direct edits. They were copied to "' + backup.name + '" before syncing.' : null);
  } catch (e) {
    addHistory_(pair.id, { action: 'error', message: e.message });
    return finish_(pair, 'error', e.message, {}, 'Error syncing "' + pair.docxName + '": ' + e.message);
  }
}

function finish_(pair, status, message, extra, notify) {
  pair.status = status;
  pair.message = message;
  pair.lastCheckedAt = new Date().toISOString();
  Object.assign(pair, extra || {});
  savePair_(pair);
  return { status: status, notify: notify || null };
}

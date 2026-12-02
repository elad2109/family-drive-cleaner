/**
 * 🧹 ניקוי משפחתי חכם לדרייב ולמייל (Google Sheets + Apps Script)
 * גרסה: 1.0 | מצב ברירת מחדל: בידוד והתראה בלבד (אפס מחיקה עיוורת)
 *
 * דרישה חד פעמית בהתקנה:
 * בעורך Apps Script -> לחץ על Services (+) בצד שמאל -> הוסף "Drive API" (v3).
 */

const CONFIG = {
  QUARANTINE_FOLDER_NAME: '_הסגר_כפילויות_לבדיקה',
  MAX_RUNTIME_MS: 260 * 1000, // 4 דקות ו-20 שניות (בטיחות מתחת למגבלת 6 דקות)
  GMAIL_NOISE_DAYS: 180,      // מנקה רק רעש ישן מעל חצי שנה
  GMAIL_BATCH_LIMIT: 100,     // כמות שרשורים מקסימלית להרצה (בטיחות)
  TOP_LARGE_FILES: 50,
  MIN_DUPLICATE_BYTES: 100 * 1024, // מתעלם מקבצים זעירים מתחת ל-100KB
  STATE_KEY: 'FAMILY_CLEANER_SCAN_STATE_V2',
  DRIVE_QUERY: "'me' in owners and trashed = false and mimeType != 'application/vnd.google-apps.folder' and mimeType != 'application/vnd.google-apps.shortcut'"
};

/**
 * מוסיף תפריט עברי נוח בראש גיליון Google Sheets
 */
function onOpen() {
  ensureWelcomeTab_(SpreadsheetApp.getActiveSpreadsheet());
  SpreadsheetApp.getUi()
    .createMenu('🧹 ניקוי משפחתי')
    .addItem('1. סרוק כפילויות וקבצים גדולים (קריאה בלבד)', 'RUN_01_scanDriveReport')
    .addItem('2. בודד כפילויות לתיקיית הסגר (ללא מחיקה)', 'RUN_02_quarantineDuplicates')
    .addSeparator()
    .addItem('3א. בדיקה יבשה של רעש במייל (ללא מחיקה)', 'RUN_03a_dryRunGmailNoise')
    .addItem('3ב. העבר רעש ישן במייל לאשפה (מעל חצי שנה)', 'RUN_03b_cleanGmailNoise')
    .addSeparator()
    .addItem('4. רוקן תיקיית הסגר לאשפת הדרייב (אישור כפול)', 'RUN_04_trashQuarantineFolder')
    .addSeparator()
    .addItem('5. הפעל ניקוי והתראה אוטומטית פעם בשבוע', 'RUN_05_setupWeeklyTrigger')
    .addItem('6. בטל הרצה שבועית אוטומטית', 'RUN_06_removeWeeklyTrigger')
    .addToUi();
}

/**
 * מוודא ש-Drive API v3 מופעל בפרויקט
 */
function assertDriveApiEnabled_() {
  if (typeof Drive === 'undefined' || !Drive.Files) {
    const msg =
      'חסר חיבור ל-Drive API.\n' +
      'במסך Apps Script לחץ על "+" ליד Services בצד שמאל, בחר Drive API (גרסה v3) ולחץ Add.';
    try {
      SpreadsheetApp.getUi().alert('הגדרה חד פעמית נדרשת', msg, SpreadsheetApp.getUi().ButtonSet.OK);
    } catch (e) {}
    throw new Error(msg);
  }
}

/**
 * 1. סריקת דרייב מלאה (קריאה בלבד) עם תמיכה בהמשך אוטומטי ללא קיצוץ שקט
 */
function RUN_01_scanDriveReport() {
  assertDriveApiEnabled_();
  const startTime = Date.now();
  const props = PropertiesService.getUserProperties();
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const rawSheet = getOrCreateSheet_(ss, '_נתוני_סריקה_גולמיים', true);
  const metaSheet = getOrCreateSheet_(ss, '_סטטוס_ריצה', false);

  let state = null;
  try {
    const saved = props.getProperty(CONFIG.STATE_KEY);
    if (saved) state = JSON.parse(saved);
  } catch (e) {
    state = null;
  }

  if (!state || state.status === 'COMPLETE' || state.query !== CONFIG.DRIVE_QUERY) {
    rawSheet.clearContents();
    rawSheet.appendRow(['id', 'name', 'size', 'md5', 'modifiedTime', 'parents', 'webViewLink']);
    state = {
      status: 'IN_PROGRESS',
      query: CONFIG.DRIVE_QUERY,
      pageToken: null,
      totalScanned: 0,
      totalBytes: 0,
      startedAt: new Date().toISOString()
    };
  }

  ensureWelcomeTab_(ss);
  writeMeta_(metaSheet, `RUNNING (סורק עכשיו... ${state.totalScanned} קבצים עד כה)`, state, 0, 0);
  SpreadsheetApp.flush();

  let rowsBuffer = [];
  let pageToken = state.pageToken;
  let timedOut = false;

  do {
    if (Date.now() - startTime > CONFIG.MAX_RUNTIME_MS) {
      timedOut = true;
      break;
    }

    const listParams = {
      q: CONFIG.DRIVE_QUERY,
      fields: 'nextPageToken, files(id, name, size, md5Checksum, modifiedTime, parents, webViewLink)',
      pageSize: 500
    };
    if (pageToken) {
      listParams.pageToken = pageToken;
    }

    let res;
    try {
      res = Drive.Files.list(listParams);
    } catch (err) {
      // אם pageToken ישן פג תוקף או לא תואם לשאילתה, מאפסים ומתחילים נקי מעמוד 1
      if (pageToken && String(err.message || err).indexOf('Invalid Value') !== -1) {
        props.deleteProperty(CONFIG.STATE_KEY);
        rawSheet.clearContents();
        rawSheet.appendRow(['id', 'name', 'size', 'md5', 'modifiedTime', 'parents', 'webViewLink']);
        state = {
          status: 'IN_PROGRESS',
          query: CONFIG.DRIVE_QUERY,
          pageToken: null,
          totalScanned: 0,
          totalBytes: 0,
          startedAt: new Date().toISOString()
        };
        pageToken = null;
        delete listParams.pageToken;
        res = Drive.Files.list(listParams);
      } else {
        throw err;
      }
    }

    const files = res.files || [];
    for (let i = 0; i < files.length; i++) {
      const f = files[i];
      const size = Number(f.size || 0);
      state.totalScanned += 1;
      state.totalBytes += size;
      // שומר בגיליון רק קבצים עם נפח ממשי כדי להאיץ סריקה ולמנוע רעש של קבצי מערכת ריקים
      if (size >= CONFIG.MIN_DUPLICATE_BYTES) {
        rowsBuffer.push([
          f.id || '',
          f.name || '',
          size,
          f.md5Checksum || '',
          f.modifiedTime || '',
          (f.parents || []).join(','),
          f.webViewLink || ''
        ]);
      }
    }

    if (rowsBuffer.length >= 1000) {
      appendRowsFast_(rawSheet, rowsBuffer);
      rowsBuffer = [];
      writeMeta_(metaSheet, `RUNNING (סורק עכשיו... ${state.totalScanned} קבצים עד כה)`, state, 0, 0);
      SpreadsheetApp.flush();
    }

    pageToken = res.nextPageToken || null;
    state.pageToken = pageToken;
  } while (pageToken);

  if (rowsBuffer.length > 0) {
    appendRowsFast_(rawSheet, rowsBuffer);
  }

  if (timedOut) {
    state.status = 'IN_PROGRESS';
    props.setProperty(CONFIG.STATE_KEY, JSON.stringify(state));
    writeMeta_(metaSheet, 'IN_PROGRESS (הסריקה ממשיכה אוטומטית בעוד דקה)', state, 0, 0);
    scheduleOneShotResume_('RUN_01_scanDriveReport');
    notifyUser_(
      'הסריקה עדיין רצה',
      `נסרקו עד כה ${state.totalScanned} קבצים. כדי לא להיקטע, המשך הסריקה תוזמן אוטומטית לעוד דקה.`
    );
    return;
  }

  // סיום מלא: בונים את דוחות הכפילויות והקבצים הגדולים
  const summary = buildReportsFromRaw_(ss, rawSheet);
  state.status = 'COMPLETE';
  state.pageToken = null;
  props.deleteProperty(CONFIG.STATE_KEY);
  clearResumeTriggers_('RUN_01_scanDriveReport');
  writeMeta_(metaSheet, 'COMPLETE (סריקה מלאה 100%)', state, summary.dupCount, summary.dupBytes);

  notifyUser_(
    'הסריקה הסתיימה בהצלחה',
    `נסרקו ${state.totalScanned} קבצים (${formatMB_(state.totalBytes)}).\n` +
    `נמצאו ${summary.dupCount} קבצים כפולים זהים (חיסכון אפשרי: ${formatMB_(summary.dupBytes)}).\n` +
    'בדוק את הלשוניות "כפילויות_זהות" ו-"50_הקבצים_הכבדים".'
  );
}

/**
 * מעבד את הנתונים הגולמיים ללשוניות אנושיות ברורות
 */
function buildReportsFromRaw_(ss, rawSheet) {
  const data = rawSheet.getDataRange().getValues();
  const byHash = {};
  const allFiles = [];

  for (let i = 1; i < data.length; i++) {
    const [id, name, sizeRaw, md5, modifiedTime, parents, link] = data[i];
    const size = Number(sizeRaw || 0);
    const item = { id, name, size, md5, modifiedTime, parents, link };
    allFiles.push(item);

    if (md5 && size >= CONFIG.MIN_DUPLICATE_BYTES) {
      const key = `${md5}_${size}`;
      if (!byHash[key]) byHash[key] = [];
      byHash[key].push(item);
    }
  }

  // 1. כפילויות זהות ב-100%
  const dupSheet = getOrCreateSheet_(ss, 'כפילויות_זהות', false);
  dupSheet.clearContents();
  dupSheet.appendRow(['פעולה', 'שם קובץ', 'גודל (MB)', 'תאריך עדכון', 'קישור לקובץ', 'קבוצת כפילות', 'מזהה קובץ', 'תיקיות מקור']);

  const dupRows = [];
  let dupCount = 0;
  let dupBytes = 0;
  let groupIdx = 0;

  Object.keys(byHash).forEach((key) => {
    const group = byHash[key];
    if (group.length < 2) return;
    groupIdx += 1;
    // שומר את העותק הוותיק ביותר כמקור, ומסמן את השאר לבידוד
    group.sort((a, b) => String(a.modifiedTime).localeCompare(String(b.modifiedTime)));
    group.forEach((item, idx) => {
      const action = idx === 0 ? 'שמור (מקור)' : 'כפילות_לבידוד';
      if (idx > 0) {
        dupCount += 1;
        dupBytes += item.size;
      }
      dupRows.push([
        action,
        item.name,
        Number((item.size / (1024 * 1024)).toFixed(2)),
        item.modifiedTime,
        item.link,
        `קבוצה ${groupIdx}`,
        item.id,
        item.parents
      ]);
    });
  });

  if (dupRows.length > 0) {
    appendRowsFast_(dupSheet, dupRows);
  }
  dupSheet.setFrozenRows(1);

  // 2. 50 הקבצים הכבדים ביותר
  const largeSheet = getOrCreateSheet_(ss, '50_הקבצים_הכבדים', false);
  largeSheet.clearContents();
  largeSheet.appendRow(['דירוג', 'שם קובץ', 'גודל (MB)', 'תאריך עדכון', 'קישור לקובץ']);

  allFiles.sort((a, b) => b.size - a.size);
  const top = allFiles.slice(0, CONFIG.TOP_LARGE_FILES);
  const largeRows = top.map((item, idx) => [
    idx + 1,
    item.name,
    Number((item.size / (1024 * 1024)).toFixed(2)),
    item.modifiedTime,
    item.link
  ]);
  if (largeRows.length > 0) {
    appendRowsFast_(largeSheet, largeRows);
  }
  largeSheet.setFrozenRows(1);

  return { dupCount, dupBytes };
}

/**
 * 2. מעביר אך ורק עותקים המסומנים "כפילות_לבידוד" לתיקיית הסגר אחת (אפס מחיקה)
 */
function RUN_02_quarantineDuplicates() {
  assertDriveApiEnabled_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const dupSheet = ss.getSheetByName('כפילויות_זהות');
  if (!dupSheet) {
    notifyUser_('אין דוח כפילויות', 'הרץ קודם את שלב 1 (סריקת כפילויות).');
    return;
  }

  const data = dupSheet.getDataRange().getValues();
  const toMove = [];
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === 'כפילות_לבידוד') {
      toMove.push({
        rowNum: i + 1,
        name: data[i][1],
        sizeMb: data[i][2],
        fileId: data[i][6],
        parents: data[i][7]
      });
    }
  }

  if (toMove.length === 0) {
    notifyUser_('אין כפילויות להעברה', 'לא נמצאו שורות המסומנות "כפילות_לבידוד".');
    return;
  }

  const ui = SpreadsheetApp.getUi();
  const confirm = ui.alert(
    'אישור העברה לתיקיית הסגר (ללא מחיקה)',
    `להעביר ${toMove.length} קבצים כפולים לתיקייה "${CONFIG.QUARANTINE_FOLDER_NAME}"?\n` +
    'שום קובץ לא נמחק בשלב הזה, והמקור נשאר בדיוק במקומו.',
    ui.ButtonSet.YES_NO
  );
  if (confirm !== ui.Button.YES) return;

  const qFolder = getOrCreateQuarantineFolder_();
  const qId = qFolder.getId();
  const logSheet = getOrCreateSheet_(ss, 'לוג_הסגר_ושחזור', false);
  if (logSheet.getLastRow() === 0) {
    logSheet.appendRow(['תאריך העברה', 'שם קובץ', 'גודל (MB)', 'מזהה קובץ', 'תיקיות מקור לפני העברה', 'סטטוס']);
  }

  let moved = 0;
  let failed = 0;
  const logRows = [];

  for (let i = 0; i < toMove.length; i++) {
    const item = toMove[i];
    try {
      const meta = Drive.Files.get(item.fileId, { fields: 'parents' });
      const prevParents = (meta.parents || []).join(',');
      if (prevParents === qId) continue;

      const updateOpts = {
        addParents: qId,
        fields: 'id, parents'
      };
      if (prevParents) {
        updateOpts.removeParents = prevParents;
      }
      Drive.Files.update({}, item.fileId, null, updateOpts);

      dupSheet.getRange(item.rowNum, 1).setValue('הועבר_להסגר');
      logRows.push([new Date().toISOString(), item.name, item.sizeMb, item.fileId, prevParents, 'בהסגר']);
      moved += 1;
    } catch (e) {
      logRows.push([new Date().toISOString(), item.name, item.sizeMb, item.fileId, item.parents, `שגיאה: ${e.message}`]);
      failed += 1;
    }
  }

  if (logRows.length > 0) {
    appendRowsFast_(logSheet, logRows);
  }

  notifyUser_(
    'הבידוד הסתיים',
    `הועברו ${moved} קבצים כפולים לתיקייה "${CONFIG.QUARANTINE_FOLDER_NAME}" (שגיאות: ${failed}).\n` +
    'אפשר לעבור על התיקייה בדרייב, ורק כשבטוחים להריץ את שלב 4.'
  );
}

/**
 * 3א. בדיקה יבשה של רעש במייל (לא מוחק כלום, רק סופר ומדווח)
 */
function RUN_03a_dryRunGmailNoise() {
  return runGmailNoiseCleanup_(true);
}

/**
 * 3ב. העברת רעש ישן במייל לאשפה (נשמר באשפה 30 יום)
 */
function RUN_03b_cleanGmailNoise() {
  return runGmailNoiseCleanup_(false);
}

function runGmailNoiseCleanup_(dryRun) {
  const query =
    `(category:promotions OR category:social OR subject:("verification code" OR "קוד אימות" OR "security alert" OR "התראת אבטחה" OR "OTP")) ` +
    `-is:starred -in:chats older_than:${CONFIG.GMAIL_NOISE_DAYS}d`;

  const threads = GmailApp.search(query, 0, CONFIG.GMAIL_BATCH_LIMIT);
  const count = threads.length;

  if (dryRun) {
    const sampleSubjects = threads.slice(0, 8).map((t) => `• ${t.getFirstMessageSubject()}`).join('\n');
    notifyUser_(
      'בדיקה יבשה למייל (ללא מחיקה)',
      `נמצאו ${count} שרשורי רעש ישנים (מעל ${CONFIG.GMAIL_NOISE_DAYS} ימים, ללא כוכב).\n\nדוגמאות:\n${sampleSubjects || 'אין הודעות מתאימות.'}`
    );
    return count;
  }

  if (count === 0) {
    notifyUser_('המייל נקי מרעש ישן', 'לא נמצאו שרשורי מבצעים או קודי אימות ישנים להעברה לאשפה.');
    return 0;
  }

  // באישור אינטראקטיבי שואל לפני העברה לאשפה; בהרצה שבועית רץ אוטומטית
  let isInteractive = false;
  try {
    const ui = SpreadsheetApp.getUi();
    isInteractive = true;
    const ans = ui.alert(
      'אישור ניקוי רעש במייל',
      `להעביר ${count} שרשורים של מבצעים, רשתות חברתיות וקודי אימות ישנים (מעל חצי שנה, ללא כוכב) לאשפה?\n` +
      'הודעות באשפה נשמרות בגוגל עוד 30 יום לפני מחיקה סופית.',
      ui.ButtonSet.YES_NO
    );
    if (ans !== ui.Button.YES) return 0;
  } catch (e) {
    isInteractive = false;
  }

  GmailApp.moveThreadsToTrash(threads);

  if (isInteractive) {
    notifyUser_('ניקוי המייל הושלם', `הועברו ${count} שרשורי רעש ישנים לאשפה.`);
  }
  return count;
}

/**
 * 4. העברת כל תכולת תיקיית ההסגר לאשפת הדרייב (אישור כפול)
 */
function RUN_04_trashQuarantineFolder() {
  const ui = SpreadsheetApp.getUi();
  const folders = DriveApp.getFoldersByName(CONFIG.QUARANTINE_FOLDER_NAME);
  if (!folders.hasNext()) {
    ui.alert('אין תיקיית הסגר', `התיקייה "${CONFIG.QUARANTINE_FOLDER_NAME}" לא קיימת או כבר ריקה.`, ui.ButtonSet.OK);
    return;
  }

  const folder = folders.next();
  const files = folder.getFiles();
  const list = [];
  let totalBytes = 0;

  while (files.hasNext()) {
    const f = files.next();
    list.push(f);
    totalBytes += f.getSize();
  }

  if (list.length === 0) {
    ui.alert('תיקיית ההסגר ריקה', 'אין קבצים למחיקה בתוך תיקיית ההסגר.', ui.ButtonSet.OK);
    return;
  }

  const firstConfirm = ui.alert(
    'אישור ראשון מתוך 2',
    `בתיקיית ההסגר "${CONFIG.QUARANTINE_FOLDER_NAME}" יש ${list.length} קבצים (${formatMB_(totalBytes)}).\n` +
    'להעביר את כולם לאשפת הדרייב? (יישמרו באשפה עוד 30 יום לפני מחיקה סופית).',
    ui.ButtonSet.YES_NO
  );
  if (firstConfirm !== ui.Button.YES) return;

  const secondConfirm = ui.alert(
    'אישור סופי (2 מתוך 2)',
    `אישור אחרון: מעבירים ${list.length} קבצים כפולים מתיקיית ההסגר לאשפה. להמשיך?`,
    ui.ButtonSet.YES_NO
  );
  if (secondConfirm !== ui.Button.YES) return;

  list.forEach((f) => f.setTrashed(true));
  ui.alert('בוצע בהצלחה', `הועברו ${list.length} קבצים (${formatMB_(totalBytes)}) לאשפת הדרייב.`, ui.ButtonSet.OK);
}

/**
 * 5. הרצה שבועית אוטומטית (בידוד והתראה במייל בלבד)
 */
function TRIGGER_weeklyMaintenanceJob() {
  const trashedMailCount = runGmailNoiseCleanup_(false);
  let quarantineCount = 0;
  let quarantineBytes = 0;

  const folders = DriveApp.getFoldersByName(CONFIG.QUARANTINE_FOLDER_NAME);
  if (folders.hasNext()) {
    const files = folders.next().getFiles();
    while (files.hasNext()) {
      const f = files.next();
      quarantineCount += 1;
      quarantineBytes += f.getSize();
    }
  }

  const email = Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail();
  if (!email) return;

  const ssUrl = SpreadsheetApp.getActiveSpreadsheet().getUrl();
  const body =
    `שלום,\n\n` +
    `עדכון שבועי קצר מהסקריפט המשפחתי:\n` +
    `• מייל: הועברו ${trashedMailCount} שרשורי רעש ישנים (מבצעים וקודי אימות מעל חצי שנה) לאשפה.\n` +
    `• דרייב: ממתינים כרגע ${quarantineCount} קבצים כפולים (${formatMB_(quarantineBytes)}) בתיקיית ההסגר.\n\n` +
    `לפתיחת הגיליון והדוחות: ${ssUrl}\n` +
    `שום קובץ חשוב או זיכרון לא נמחק אוטומטית.`;

  MailApp.sendEmail(email, '🧹 סיכום שבועי: ניקוי רעש במייל ובדרייב', body);
}

function RUN_05_setupWeeklyTrigger() {
  removeWeeklyTrigger_(true);
  ScriptApp.newTrigger('TRIGGER_weeklyMaintenanceJob')
    .timeBased()
    .onWeekDay(ScriptApp.WeekDay.SUNDAY)
    .atHour(9)
    .create();
  notifyUser_('האוטומציה הופעלה', 'הסקריפט ירוץ מעכשיו כל יום ראשון בשעה 09:00 וישלח לך מייל סיכום קצר.');
}

function RUN_06_removeWeeklyTrigger() {
  removeWeeklyTrigger_(false);
}

function removeWeeklyTrigger_(silent) {
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach((t) => {
    if (t.getHandlerFunction() === 'TRIGGER_weeklyMaintenanceJob') {
      ScriptApp.deleteTrigger(t);
    }
  });
  if (!silent) {
    notifyUser_('האוטומציה בוטלה', 'בוטלה ההרצה השבועית האוטומטית.');
  }
}

/* ==================== פונקציות עזר ==================== */

function ensureWelcomeTab_(ss) {
  let welcome = ss.getSheetByName('🏠 התחל_כאן');
  if (welcome) return welcome;

  const sheet1 = ss.getSheetByName('Sheet1') || ss.getSheetByName('גיליון1');
  if (sheet1 && sheet1.getLastRow() === 0) {
    welcome = sheet1;
    welcome.setName('🏠 התחל_כאן');
  } else {
    welcome = ss.insertSheet('🏠 התחל_כאן', 0);
  }

  welcome.setRightToLeft(true);
  const rows = [
    ['🧹 ברוכים הבאים לניקוי המשפחתי של הדרייב והמייל', ''],
    ['שלב', 'מה לעשות (אפס פחד למחוק זיכרונות)'],
    ['1', 'לחצו בתפריט העליון על "🧹 ניקוי משפחתי" -> "1. סרוק כפילויות וקבצים גדולים" (קריאה בלבד).'],
    ['2', 'עקבו אחר ההתקדמות בלשונית "_סטטוס_ריצה". בסיום יופיעו לשוניות "כפילויות_זהות" ו"50_הקבצים_הכבדים".'],
    ['3', 'לחצו על "2. בודד כפילויות לתיקיית הסגר" כדי להעביר עותקים כפולים בלבד לתיקיית הסגר ללא מחיקה.'],
    ['4', 'הריצו "3א. בדיקה יבשה של רעש במייל" ואז "3ב" לניקוי מבצעים וקודי אימות ישנים (מעל חצי שנה, ללא כוכב).'],
    ['5', 'רק אחרי שבדקתם את תיקיית ההסגר, הריצו "4. רוקן תיקיית הסגר" (אישור כפול) ו"5. הפעל ניקוי שבועי".']
  ];
  welcome.getRange(1, 1, rows.length, 2).setValues(rows);
  welcome.getRange('A1:B1').merge().setFontWeight('bold').setFontSize(14).setBackground('#e8f0fe');
  welcome.getRange('A2:B2').setFontWeight('bold').setBackground('#f1f5f9');
  welcome.setColumnWidth(1, 70);
  welcome.setColumnWidth(2, 680);
  return welcome;
}

function getOrCreateSheet_(ss, name, hidden) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) sheet = ss.insertSheet(name);
  if (hidden) sheet.hideSheet();
  return sheet;
}

function appendRowsFast_(sheet, rows) {
  if (!rows || rows.length === 0) return;
  const startRow = sheet.getLastRow() + 1;
  sheet.getRange(startRow, 1, rows.length, rows[0].length).setValues(rows);
}

function getOrCreateQuarantineFolder_() {
  const it = DriveApp.getFoldersByName(CONFIG.QUARANTINE_FOLDER_NAME);
  if (it.hasNext()) return it.next();
  return DriveApp.createFolder(CONFIG.QUARANTINE_FOLDER_NAME);
}

function writeMeta_(sheet, status, state, dupCount, dupBytes) {
  sheet.clearContents();
  sheet.appendRow(['מדד', 'ערך']);
  sheet.appendRow(['סטטוס סריקה', status]);
  sheet.appendRow(['עדכון אחרון', new Date().toLocaleString('he-IL')]);
  sheet.appendRow(['סה"כ קבצים שנסרקו', state.totalScanned]);
  sheet.appendRow(['סה"כ נפח בדרייב', formatMB_(state.totalBytes)]);
  sheet.appendRow(['כפילויות זהות שנמצאו', dupCount]);
  sheet.appendRow(['נפח שניתן לחסוך מכפילויות', formatMB_(dupBytes)]);
  sheet.setFrozenRows(1);
}

function scheduleOneShotResume_(fnName) {
  clearResumeTriggers_(fnName);
  ScriptApp.newTrigger(fnName).timeBased().after(60 * 1000).create();
}

function clearResumeTriggers_(fnName) {
  ScriptApp.getProjectTriggers().forEach((t) => {
    if (t.getHandlerFunction() === fnName) ScriptApp.deleteTrigger(t);
  });
}

function formatMB_(bytes) {
  const mb = Number(bytes || 0) / (1024 * 1024);
  if (mb >= 1024) return `${(mb / 1024).toFixed(2)} GB`;
  return `${mb.toFixed(1)} MB`;
}

function notifyUser_(title, msg) {
  try {
    SpreadsheetApp.getUi().alert(title, msg, SpreadsheetApp.getUi().ButtonSet.OK);
  } catch (e) {
    Logger.log(`${title}: ${msg}`);
  }
}

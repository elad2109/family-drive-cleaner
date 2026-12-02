/**
 * 🧹 ניקוי משפחתי חכם לדרייב ולמייל / Smart Drive & Gmail Cleaner (Google Sheets + Apps Script)
 * גרסה: 2.0 | דו לשוני אוטומטי (עברית / English) | ברירת מחדל: בדיקה וריכוז ללא מחיקה עיוורת
 *
 * דרישה חד פעמית בהתקנה / One-time setup:
 * בעורך Apps Script -> לחץ על Services (+) בצד שמאל -> הוסף "Drive API" (v3).
 */

const CONFIG = {
  REVIEW_FOLDER_HE: '_כפילויות_לבדיקה_לפני_מחיקה',
  REVIEW_FOLDER_EN: '_Duplicates_Review_Before_Delete',
  MAX_RUNTIME_MS: 260 * 1000, // 4m20s safety margin under 6m limit
  GMAIL_NOISE_DAYS: 180,      // Only noise older than 6 months
  GMAIL_BATCH_LIMIT: 100,     // Max threads per run
  TOP_LARGE_FILES: 50,
  MIN_DUPLICATE_BYTES: 100 * 1024, // Ignore tiny files under 100KB
  STATE_KEY: 'FAMILY_CLEANER_SCAN_STATE_V2',
  LANG_KEY: 'FAMILY_CLEANER_LANG_V1',
  DRIVE_QUERY: "'me' in owners and trashed = false and mimeType != 'application/vnd.google-apps.folder' and mimeType != 'application/vnd.google-apps.shortcut'"
};

const I18N = {
  he: {
    menuTitle: '🧹 ניקוי משפחתי',
    m1: '1. סרוק כפילויות וקבצים גדולים (קריאה בלבד)',
    m2: '2. רכז כפילויות בתיקיית בדיקה (ללא מחיקה)',
    m3a: '3א. תצוגה מקדימה למייל (בלי למחוק כלום)',
    m3b: '3ב. העבר רעש ישן במייל לאשפה (מעל חצי שנה)',
    m4: '4. מחק את תיקיית הכפילויות לאשפה (אישור כפול)',
    m5: '5. הפעל ניקוי והתראה אוטומטית פעם בשבוע',
    m6: '6. בטל הרצה שבועית אוטומטית',
    mLang: '🌐 Switch to English',
    tabWelcome: '🏠 התחל_כאן',
    tabRaw: '_נתוני_סריקה_גולמיים',
    tabMeta: '_סטטוס_ריצה',
    tabDup: 'כפילויות_זהות',
    tabLarge: '50_הקבצים_הכבדים',
    tabLog: 'לוג_העברה_ושחזור',
    actionKeep: 'שמור (מקור)',
    actionMove: 'כפילות_לבדיקה',
    actionMoved: 'הועבר_לתיקיית_בדיקה',
    welcomeTitle: '🧹 ברוכים הבאים! ניקוי קל ובטוח לדרייב ולמייל (בלי לגעת בזיכרונות)',
    welcomeCol1: 'שלב',
    welcomeCol2: 'מה עושים (מדריך מצולם: https://elad2109.github.io/family-drive-cleaner/)',
    welcomeRows: [
      ['1', 'לוחצים למעלה על התפריט "🧹 ניקוי משפחתי" ובוחרים "1. סרוק כפילויות וקבצים גדולים" (לא מוחק כלום, רק בודק).'],
      ['2', 'רואים בזמן אמת שזה עובד בלשונית הסטטוס. בסיום יופיעו רשימת הקבצים הכפולים ורשימת 50 הקבצים הכבדים.'],
      ['3', 'לוחצים על "2. רכז כפילויות בתיקיית בדיקה" — רק עותקים כפולים עוברים לתיקייה אחת בדרייב, והמקור נשאר במקום.'],
      ['4', 'למייל: לוחצים "3א. תצוגה מקדימה" כדי להציץ בדוגמאות, ואז "3ב" לניקוי מבצעים וקודי אימות ישנים (מעל חצי שנה).'],
      ['5', 'אחרי שהצצתם בתיקיית הכפילויות בדרייב, אפשר ללחוץ "4" להעברה לאשפה (נשמר 30 יום) ו"5" לניקוי שבועי אוטומטי.']
    ],
    needDriveTitle: 'הגדרה חד פעמית נדרשת',
    needDriveMsg: 'חסר חיבור ל-Drive API.\nבמסך Apps Script לחץ על "+" ליד Services בצד שמאל, בחר Drive API (גרסה v3) ולחץ Add.',
    runningStatus: (n) => `RUNNING (סורק עכשיו... ${n} קבצים עד כה)`,
    pausedStatus: 'IN_PROGRESS (הסריקה ממשיכה אוטומטית בעוד דקה)',
    completeStatus: 'COMPLETE (סריקה מלאה 100%)',
    pausedTitle: 'הסריקה עדיין רצה',
    pausedMsg: (n) => `נסרקו עד כה ${n} קבצים. כדי לא להיקטע, המשך הסריקה תוזמן אוטומטית לעוד דקה.`,
    doneTitle: 'הסריקה הסתיימה בהצלחה',
    doneMsg: (total, totalSize, dups, dupSize) =>
      `נסרקו ${total} קבצים (${totalSize}).\nנמצאו ${dups} קבצים כפולים זהים (חיסכון אפשרי: ${dupSize}).\nבדוק את הלשוניות "כפילויות_זהות" ו-"50_הקבצים_הכבדים".`,
    noDupSheetTitle: 'אין דוח כפילויות',
    noDupSheetMsg: 'הרץ קודם את שלב 1 (סריקת כפילויות).',
    noDupRowsTitle: 'אין כפילויות להעברה',
    noDupRowsMsg: 'לא נמצאו שורות המסומנות להעברה לתיקיית הבדיקה.',
    moveConfirmTitle: 'אישור ריכוז כפילויות (ללא מחיקה)',
    moveConfirmMsg: (n, folder) =>
      `להעביר ${n} קבצים כפולים לתיקייה "${folder}"?\nשום קובץ לא נמחק בשלב הזה, והמקור נשאר בדיוק במקומו.`,
    moveDoneTitle: 'ריכוז הכפילויות הסתיים',
    moveDoneMsg: (m, folder, f) =>
      `הועברו ${m} קבצים כפולים לתיקייה "${folder}" (שגיאות: ${f}).\nאפשר לעבור על התיקייה בדרייב, ורק כשבטוחים להריץ את שלב 4.`,
    gmailPreviewTitle: 'תצוגה מקדימה למייל (ללא מחיקה)',
    gmailPreviewMsg: (c, days, samples) =>
      `נמצאו ${c} שרשורי רעש ישנים (מעל ${days} ימים, ללא כוכב).\n\nדוגמאות:\n${samples || 'אין הודעות מתאימות.'}`,
    gmailCleanTitle: 'המייל נקי מרעש ישן',
    gmailCleanMsg: 'לא נמצאו שרשורי מבצעים או קודי אימות ישנים להעברה לאשפה.',
    gmailConfirmTitle: 'אישור ניקוי רעש במייל',
    gmailConfirmMsg: (c) =>
      `להעביר ${c} שרשורים של מבצעים, רשתות חברתיות וקודי אימות ישנים (מעל חצי שנה, ללא כוכב) לאשפה?\nהודעות באשפה נשמרות בגוגל עוד 30 יום לפני מחיקה סופית.`,
    gmailDoneTitle: 'ניקוי המייל הושלם',
    gmailDoneMsg: (c) => `הועברו ${c} שרשורי רעש ישנים לאשפה.`,
    noFolderTitle: 'אין תיקיית בדיקה',
    noFolderMsg: (folder) => `התיקייה "${folder}" לא קיימת או כבר ריקה.`,
    emptyFolderTitle: 'תיקיית הבדיקה ריקה',
    emptyFolderMsg: 'אין קבצים למחיקה בתוך תיקיית הכפילויות.',
    delConfirm1Title: 'אישור ראשון מתוך 2',
    delConfirm1Msg: (folder, n, size) =>
      `בתיקייה "${folder}" יש ${n} קבצים (${size}).\nלהעביר את כולם לאשפת הדרייב? (יישמרו באשפה עוד 30 יום לפני מחיקה סופית).`,
    delConfirm2Title: 'אישור סופי (2 מתוך 2)',
    delConfirm2Msg: (n) => `אישור אחרון: מעבירים ${n} קבצים כפולים מתיקיית הבדיקה לאשפה. להמשיך?`,
    delDoneTitle: 'בוצע בהצלחה',
    delDoneMsg: (n, size) => `הועברו ${n} קבצים (${size}) לאשפת הדרייב.`,
    trigOnTitle: 'האוטומציה הופעלה',
    trigOnMsg: 'הסקריפט ירוץ מעכשיו כל יום ראשון בשעה 09:00 וישלח לך מייל סיכום קצר.',
    trigOffTitle: 'האוטומציה בוטלה',
    trigOffMsg: 'בוטלה ההרצה השבועית האוטומטית.',
    langSwitchedTitle: 'השפה הוחלפה',
    langSwitchedMsg: 'התפריט והודעות המערכת עברו לעברית.',
    emailSubj: '🧹 סיכום שבועי: ניקוי רעש במייל ובדרייב',
    emailBody: (mCount, qCount, qSize, url) =>
      `שלום,\n\nעדכון שבועי קצר מהסקריפט:\n• מייל: הועברו ${mCount} שרשורי רעש ישנים (מבצעים וקודי אימות מעל חצי שנה) לאשפה.\n• דרייב: ממתינים כרגע ${qCount} קבצים כפולים (${qSize}) בתיקיית הבדיקה לפני מחיקה.\n\nלפתיחת הגיליון והדוחות: ${url}\nשום קובץ חשוב או זיכרון לא נמחק אוטומטית.`,
    metaHeaders: ['מדד', 'ערך'],
    metaLabels: ['סטטוס סריקה', 'עדכון אחרון', 'סה"כ קבצים שנסרקו', 'סה"כ נפח בדרייב', 'כפילויות זהות שנמצאו', 'נפח שניתן לחסוך מכפילויות'],
    dupHeaders: ['פעולה', 'שם קובץ', 'גודל (MB)', 'תאריך עדכון', 'קישור לקובץ', 'קבוצת כפילות', 'מזהה קובץ', 'תיקיות מקור'],
    largeHeaders: ['דירוג', 'שם קובץ', 'גודל (MB)', 'תאריך עדכון', 'קישור לקובץ'],
    logHeaders: ['תאריך העברה', 'שם קובץ', 'גודל (MB)', 'מזהה קובץ', 'תיקיות מקור לפני העברה', 'סטטוס'],
    logOk: 'בתיקיית בדיקה',
    groupPrefix: 'קבוצה',
    rtl: true
  },
  en: {
    menuTitle: '🧹 Drive & Gmail Cleaner',
    m1: '1. Scan Duplicates & Large Files (Read Only)',
    m2: '2. Gather Duplicates to Review Folder (No Delete)',
    m3a: '3a. Preview Gmail Noise (No Delete)',
    m3b: '3b. Move Old Gmail Noise to Trash (> 6 Months)',
    m4: '4. Move Review Folder to Drive Trash (Double Confirm)',
    m5: '5. Enable Weekly Auto Cleanup & Summary Email',
    m6: '6. Disable Weekly Auto Cleanup',
    mLang: '🌐 החלף לעברית',
    tabWelcome: '🏠 Start_Here',
    tabRaw: '_Raw_Scan_Data',
    tabMeta: '_Run_Status',
    tabDup: 'Exact_Duplicates',
    tabLarge: 'Top_50_Largest_Files',
    tabLog: 'Move_And_Rollback_Log',
    actionKeep: 'KEEP (Original)',
    actionMove: 'DUPLICATE_TO_REVIEW',
    actionMoved: 'MOVED_TO_REVIEW',
    welcomeTitle: '🧹 Welcome to Safe Drive & Gmail Cleaner',
    welcomeCol1: 'Step',
    welcomeCol2: 'What to Do (Zero Risk to Memories)',
    welcomeRows: [
      ['1', 'Click "🧹 Drive & Gmail Cleaner" -> "1. Scan Duplicates & Large Files (Read Only)".'],
      ['2', 'Watch live progress in "_Run_Status". When done, check "Exact_Duplicates" and "Top_50_Largest_Files".'],
      ['3', 'Click "2. Gather Duplicates to Review Folder" to move only duplicate copies into one folder (no delete).'],
      ['4', 'Run "3a. Preview Gmail Noise" first, then "3b" to trash old promos & OTP codes (> 6 months, unstarred).'],
      ['5', 'After reviewing the folder in Drive, run "4. Move Review Folder to Trash" and optional "5. Weekly Auto Cleanup".']
    ],
    needDriveTitle: 'One-Time Setup Required',
    needDriveMsg: 'Drive API is not enabled.\nIn Apps Script click "+" next to Services on the left, select Drive API (v3), and click Add.',
    runningStatus: (n) => `RUNNING (Scanning... ${n} files so far)`,
    pausedStatus: 'IN_PROGRESS (Auto-resuming in 1 minute)',
    completeStatus: 'COMPLETE (100% Full Scan)',
    pausedTitle: 'Scan Still Running',
    pausedMsg: (n) => `Scanned ${n} files so far. Auto-resume is scheduled in 1 minute so nothing is cut off.`,
    doneTitle: 'Scan Complete',
    doneMsg: (total, totalSize, dups, dupSize) =>
      `Scanned ${total} files (${totalSize}).\nFound ${dups} exact duplicates (potential savings: ${dupSize}).\nCheck "Exact_Duplicates" and "Top_50_Largest_Files".`,
    noDupSheetTitle: 'No Duplicates Report',
    noDupSheetMsg: 'Run Step 1 (Scan Duplicates) first.',
    noDupRowsTitle: 'No Duplicates to Move',
    noDupRowsMsg: 'No rows are marked to move to the review folder.',
    moveConfirmTitle: 'Confirm Gathering Duplicates (No Delete)',
    moveConfirmMsg: (n, folder) =>
      `Move ${n} duplicate copies into "${folder}"?\nNothing is deleted at this step, and every original stays untouched.`,
    moveDoneTitle: 'Duplicates Gathered',
    moveDoneMsg: (m, folder, f) =>
      `Moved ${m} duplicate files into "${folder}" (errors: ${f}).\nReview the folder in Drive, then run Step 4 when ready.`,
    gmailPreviewTitle: 'Gmail Noise Preview (No Delete)',
    gmailPreviewMsg: (c, days, samples) =>
      `Found ${c} old noisy threads (> ${days} days, unstarred).\n\nExamples:\n${samples || 'No matching threads.'}`,
    gmailCleanTitle: 'Gmail Is Clean',
    gmailCleanMsg: 'No old promo or verification-code threads found.',
    gmailConfirmTitle: 'Confirm Gmail Noise Cleanup',
    gmailConfirmMsg: (c) =>
      `Move ${c} old promo, social, and verification-code threads (> 6 months, unstarred) to Trash?\nItems stay in Trash for 30 days before permanent deletion.`,
    gmailDoneTitle: 'Gmail Cleanup Complete',
    gmailDoneMsg: (c) => `Moved ${c} old noisy threads to Trash.`,
    noFolderTitle: 'No Review Folder',
    noFolderMsg: (folder) => `Folder "${folder}" does not exist or is already empty.`,
    emptyFolderTitle: 'Review Folder Is Empty',
    emptyFolderMsg: 'There are no files to trash inside the review folder.',
    delConfirm1Title: 'Confirmation 1 of 2',
    delConfirm1Msg: (folder, n, size) =>
      `Folder "${folder}" contains ${n} files (${size}).\nMove all of them to Drive Trash? (Recoverable for 30 days).`,
    delConfirm2Title: 'Final Confirmation (2 of 2)',
    delConfirm2Msg: (n) => `Final check: move ${n} duplicate files from the review folder to Trash?`,
    delDoneTitle: 'Done',
    delDoneMsg: (n, size) => `Moved ${n} files (${size}) to Drive Trash.`,
    trigOnTitle: 'Weekly Automation Enabled',
    trigOnMsg: 'Runs automatically every Sunday at 09:00 and sends you a short summary email.',
    trigOffTitle: 'Weekly Automation Disabled',
    trigOffMsg: 'Stopped the weekly automated cleanup.',
    langSwitchedTitle: 'Language Switched',
    langSwitchedMsg: 'Menu and messages switched to English.',
    emailSubj: '🧹 Weekly Summary: Drive & Gmail Cleanup',
    emailBody: (mCount, qCount, qSize, url) =>
      `Hi,\n\nQuick weekly cleanup summary:\n• Gmail: moved ${mCount} old noisy threads (promos & OTP codes > 6 months) to Trash.\n• Drive: ${qCount} duplicate files (${qSize}) are waiting in your review folder.\n\nOpen Sheet: ${url}\nNo personal memories or original files were deleted automatically.`,
    metaHeaders: ['Metric', 'Value'],
    metaLabels: ['Scan Status', 'Last Updated', 'Total Files Scanned', 'Total Drive Size', 'Exact Duplicates Found', 'Potential Space Saved'],
    dupHeaders: ['Action', 'File Name', 'Size (MB)', 'Modified', 'Link', 'Duplicate Group', 'File ID', 'Original Parents'],
    largeHeaders: ['Rank', 'File Name', 'Size (MB)', 'Modified', 'Link'],
    logHeaders: ['Moved At', 'File Name', 'Size (MB)', 'File ID', 'Original Parents', 'Status'],
    logOk: 'In Review Folder',
    groupPrefix: 'Group',
    rtl: false
  }
};

function getLang_() {
  const saved = PropertiesService.getUserProperties().getProperty(CONFIG.LANG_KEY);
  if (saved === 'he' || saved === 'en') return saved;
  try {
    const loc = String(Session.getActiveUserLocale() || '').toLowerCase();
    if (loc.indexOf('he') === 0 || loc.indexOf('iw') === 0) return 'he';
  } catch (e) {}
  return 'en';
}

function t_() {
  return I18N[getLang_()];
}

function getReviewFolderName_() {
  return getLang_() === 'he' ? CONFIG.REVIEW_FOLDER_HE : CONFIG.REVIEW_FOLDER_EN;
}

/**
 * מוסיף תפריט דו לשוני אוטומטי בראש גיליון Google Sheets
 */
function onOpen() {
  const tr = t_();
  ensureWelcomeTab_(SpreadsheetApp.getActiveSpreadsheet());
  SpreadsheetApp.getUi()
    .createMenu(tr.menuTitle)
    .addItem(tr.m1, 'RUN_01_scanDriveReport')
    .addItem(tr.m2, 'RUN_02_gatherDuplicatesToReview')
    .addSeparator()
    .addItem(tr.m3a, 'RUN_03a_previewGmailNoise')
    .addItem(tr.m3b, 'RUN_03b_cleanGmailNoise')
    .addSeparator()
    .addItem(tr.m4, 'RUN_04_trashReviewFolder')
    .addSeparator()
    .addItem(tr.m5, 'RUN_05_setupWeeklyTrigger')
    .addItem(tr.m6, 'RUN_06_removeWeeklyTrigger')
    .addSeparator()
    .addItem(tr.mLang, 'RUN_07_toggleLanguage')
    .addToUi();
}

/**
 * 7. החלפת שפה ידנית בין עברית לאנגלית
 */
function RUN_07_toggleLanguage() {
  const next = getLang_() === 'he' ? 'en' : 'he';
  PropertiesService.getUserProperties().setProperty(CONFIG.LANG_KEY, next);
  onOpen();
  const tr = t_();
  notifyUser_(tr.langSwitchedTitle, tr.langSwitchedMsg);
}

function assertDriveApiEnabled_() {
  if (typeof Drive === 'undefined' || !Drive.Files) {
    const tr = t_();
    notifyUser_(tr.needDriveTitle, tr.needDriveMsg);
    throw new Error(tr.needDriveMsg);
  }
}

/**
 * 1. סריקת דרייב מלאה (קריאה בלבד) עם המשך אוטומטי והתקדמות חיה
 */
function RUN_01_scanDriveReport() {
  assertDriveApiEnabled_();
  const tr = t_();
  const startTime = Date.now();
  const props = PropertiesService.getUserProperties();
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const rawSheet = getOrCreateSheet_(ss, tr.tabRaw, true);
  const metaSheet = getOrCreateSheet_(ss, tr.tabMeta, false);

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
  writeMeta_(metaSheet, tr.runningStatus(state.totalScanned), state, 0, 0);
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
      writeMeta_(metaSheet, tr.runningStatus(state.totalScanned), state, 0, 0);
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
    writeMeta_(metaSheet, tr.pausedStatus, state, 0, 0);
    scheduleOneShotResume_('RUN_01_scanDriveReport');
    notifyUser_(tr.pausedTitle, tr.pausedMsg(state.totalScanned));
    return;
  }

  const summary = buildReportsFromRaw_(ss, rawSheet);
  state.status = 'COMPLETE';
  state.pageToken = null;
  props.deleteProperty(CONFIG.STATE_KEY);
  clearResumeTriggers_('RUN_01_scanDriveReport');
  writeMeta_(metaSheet, tr.completeStatus, state, summary.dupCount, summary.dupBytes);

  notifyUser_(
    tr.doneTitle,
    tr.doneMsg(state.totalScanned, formatMB_(state.totalBytes), summary.dupCount, formatMB_(summary.dupBytes))
  );
}

function buildReportsFromRaw_(ss, rawSheet) {
  const tr = t_();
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

  const dupSheet = getOrCreateSheet_(ss, tr.tabDup, false);
  dupSheet.clearContents();
  dupSheet.setRightToLeft(tr.rtl);
  dupSheet.appendRow(tr.dupHeaders);

  const dupRows = [];
  let dupCount = 0;
  let dupBytes = 0;
  let groupIdx = 0;

  Object.keys(byHash).forEach((key) => {
    const group = byHash[key];
    if (group.length < 2) return;
    groupIdx += 1;
    group.sort((a, b) => String(a.modifiedTime).localeCompare(String(b.modifiedTime)));
    group.forEach((item, idx) => {
      const action = idx === 0 ? tr.actionKeep : tr.actionMove;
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
        `${tr.groupPrefix} ${groupIdx}`,
        item.id,
        item.parents
      ]);
    });
  });

  if (dupRows.length > 0) {
    appendRowsFast_(dupSheet, dupRows);
  }
  dupSheet.setFrozenRows(1);

  const largeSheet = getOrCreateSheet_(ss, tr.tabLarge, false);
  largeSheet.clearContents();
  largeSheet.setRightToLeft(tr.rtl);
  largeSheet.appendRow(tr.largeHeaders);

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
 * 2. מרכז עותקים כפולים בלבד לתוך תיקיית בדיקה אחת (ללא מחיקה)
 */
function RUN_02_gatherDuplicatesToReview() {
  assertDriveApiEnabled_();
  const tr = t_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const dupSheet = ss.getSheetByName(tr.tabDup) || ss.getSheetByName(I18N.he.tabDup) || ss.getSheetByName(I18N.en.tabDup);
  if (!dupSheet) {
    notifyUser_(tr.noDupSheetTitle, tr.noDupSheetMsg);
    return;
  }

  const data = dupSheet.getDataRange().getValues();
  const toMove = [];
  for (let i = 1; i < data.length; i++) {
    const statusVal = String(data[i][0] || '');
    if (statusVal === I18N.he.actionMove || statusVal === I18N.en.actionMove) {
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
    notifyUser_(tr.noDupRowsTitle, tr.noDupRowsMsg);
    return;
  }

  const folderName = getReviewFolderName_();
  const ui = SpreadsheetApp.getUi();
  const confirm = ui.alert(
    tr.moveConfirmTitle,
    tr.moveConfirmMsg(toMove.length, folderName),
    ui.ButtonSet.YES_NO
  );
  if (confirm !== ui.Button.YES) return;

  const qFolder = getOrCreateReviewFolder_();
  const qId = qFolder.getId();
  const logSheet = getOrCreateSheet_(ss, tr.tabLog, false);
  logSheet.setRightToLeft(tr.rtl);
  if (logSheet.getLastRow() === 0) {
    logSheet.appendRow(tr.logHeaders);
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

      const updateOpts = { addParents: qId, fields: 'id, parents' };
      if (prevParents) {
        updateOpts.removeParents = prevParents;
      }
      Drive.Files.update({}, item.fileId, null, updateOpts);

      dupSheet.getRange(item.rowNum, 1).setValue(tr.actionMoved);
      logRows.push([new Date().toISOString(), item.name, item.sizeMb, item.fileId, prevParents, tr.logOk]);
      moved += 1;
    } catch (e) {
      logRows.push([new Date().toISOString(), item.name, item.sizeMb, item.fileId, item.parents, `Error: ${e.message}`]);
      failed += 1;
    }
  }

  if (logRows.length > 0) {
    appendRowsFast_(logSheet, logRows);
  }

  notifyUser_(tr.moveDoneTitle, tr.moveDoneMsg(moved, folderName, failed));
}

/**
 * 3א. תצוגה מקדימה לרעש במייל (לא מוחק כלום)
 */
function RUN_03a_previewGmailNoise() {
  return runGmailNoiseCleanup_(true);
}

/**
 * 3ב. העברת רעש ישן במייל לאשפה (נשמר באשפה 30 יום)
 */
function RUN_03b_cleanGmailNoise() {
  return runGmailNoiseCleanup_(false);
}

function runGmailNoiseCleanup_(dryRun) {
  const tr = t_();
  const query =
    `(category:promotions OR category:social OR subject:("verification code" OR "קוד אימות" OR "security alert" OR "התראת אבטחה" OR "OTP")) ` +
    `-is:starred -in:chats older_than:${CONFIG.GMAIL_NOISE_DAYS}d`;

  const threads = GmailApp.search(query, 0, CONFIG.GMAIL_BATCH_LIMIT);
  const count = threads.length;

  if (dryRun) {
    const sampleSubjects = threads.slice(0, 8).map((t) => `• ${t.getFirstMessageSubject()}`).join('\n');
    notifyUser_(tr.gmailPreviewTitle, tr.gmailPreviewMsg(count, CONFIG.GMAIL_NOISE_DAYS, sampleSubjects));
    return count;
  }

  if (count === 0) {
    notifyUser_(tr.gmailCleanTitle, tr.gmailCleanMsg);
    return 0;
  }

  let isInteractive = false;
  try {
    const ui = SpreadsheetApp.getUi();
    isInteractive = true;
    const ans = ui.alert(tr.gmailConfirmTitle, tr.gmailConfirmMsg(count), ui.ButtonSet.YES_NO);
    if (ans !== ui.Button.YES) return 0;
  } catch (e) {
    isInteractive = false;
  }

  GmailApp.moveThreadsToTrash(threads);
  if (isInteractive) {
    notifyUser_(tr.gmailDoneTitle, tr.gmailDoneMsg(count));
  }
  return count;
}

/**
 * 4. העברת תכולת תיקיית הכפילויות לאשפת הדרייב (אישור כפול)
 */
function RUN_04_trashReviewFolder() {
  const tr = t_();
  const ui = SpreadsheetApp.getUi();
  const folder = findExistingReviewFolder_();
  if (!folder) {
    ui.alert(tr.noFolderTitle, tr.noFolderMsg(getReviewFolderName_()), ui.ButtonSet.OK);
    return;
  }

  const files = folder.getFiles();
  const list = [];
  let totalBytes = 0;

  while (files.hasNext()) {
    const f = files.next();
    list.push(f);
    totalBytes += f.getSize();
  }

  if (list.length === 0) {
    ui.alert(tr.emptyFolderTitle, tr.emptyFolderMsg, ui.ButtonSet.OK);
    return;
  }

  const firstConfirm = ui.alert(
    tr.delConfirm1Title,
    tr.delConfirm1Msg(folder.getName(), list.length, formatMB_(totalBytes)),
    ui.ButtonSet.YES_NO
  );
  if (firstConfirm !== ui.Button.YES) return;

  const secondConfirm = ui.alert(
    tr.delConfirm2Title,
    tr.delConfirm2Msg(list.length),
    ui.ButtonSet.YES_NO
  );
  if (secondConfirm !== ui.Button.YES) return;

  list.forEach((f) => f.setTrashed(true));
  ui.alert(tr.delDoneTitle, tr.delDoneMsg(list.length, formatMB_(totalBytes)), ui.ButtonSet.OK);
}

/**
 * 5. טריגר שבועי אוטומטי
 */
function TRIGGER_weeklyMaintenanceJob() {
  const tr = t_();
  const trashedMailCount = runGmailNoiseCleanup_(false);
  let reviewCount = 0;
  let reviewBytes = 0;

  const folder = findExistingReviewFolder_();
  if (folder) {
    const files = folder.getFiles();
    while (files.hasNext()) {
      const f = files.next();
      reviewCount += 1;
      reviewBytes += f.getSize();
    }
  }

  const email = Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail();
  if (!email) return;

  const ssUrl = SpreadsheetApp.getActiveSpreadsheet().getUrl();
  MailApp.sendEmail(email, tr.emailSubj, tr.emailBody(trashedMailCount, reviewCount, formatMB_(reviewBytes), ssUrl));
}

function RUN_05_setupWeeklyTrigger() {
  const tr = t_();
  removeWeeklyTrigger_(true);
  ScriptApp.newTrigger('TRIGGER_weeklyMaintenanceJob')
    .timeBased()
    .onWeekDay(ScriptApp.WeekDay.SUNDAY)
    .atHour(9)
    .create();
  notifyUser_(tr.trigOnTitle, tr.trigOnMsg);
}

function RUN_06_removeWeeklyTrigger() {
  removeWeeklyTrigger_(false);
}

function removeWeeklyTrigger_(silent) {
  const tr = t_();
  ScriptApp.getProjectTriggers().forEach((t) => {
    if (t.getHandlerFunction() === 'TRIGGER_weeklyMaintenanceJob') {
      ScriptApp.deleteTrigger(t);
    }
  });
  if (!silent) {
    notifyUser_(tr.trigOffTitle, tr.trigOffMsg);
  }
}

/* ==================== פונקציות עזר פנימיות ==================== */

function ensureWelcomeTab_(ss) {
  const tr = t_();
  let welcome =
    ss.getSheetByName(tr.tabWelcome) ||
    ss.getSheetByName(I18N.he.tabWelcome) ||
    ss.getSheetByName(I18N.en.tabWelcome);

  if (!welcome) {
    const sheet1 = ss.getSheetByName('Sheet1') || ss.getSheetByName('גיליון1');
    if (sheet1 && sheet1.getLastRow() === 0) {
      welcome = sheet1;
    } else {
      welcome = ss.insertSheet(tr.tabWelcome, 0);
    }
  }

  if (welcome.getName() !== tr.tabWelcome) {
    welcome.setName(tr.tabWelcome);
  }
  welcome.clearContents();
  welcome.setRightToLeft(tr.rtl);

  const rows = [
    [tr.welcomeTitle, ''],
    [tr.welcomeCol1, tr.welcomeCol2],
    ...tr.welcomeRows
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

function findExistingReviewFolder_() {
  const names = [getReviewFolderName_(), CONFIG.REVIEW_FOLDER_HE, CONFIG.REVIEW_FOLDER_EN];
  for (let i = 0; i < names.length; i++) {
    const it = DriveApp.getFoldersByName(names[i]);
    if (it.hasNext()) return it.next();
  }
  return null;
}

function getOrCreateReviewFolder_() {
  const existing = findExistingReviewFolder_();
  if (existing) return existing;
  return DriveApp.createFolder(getReviewFolderName_());
}

function writeMeta_(sheet, status, state, dupCount, dupBytes) {
  const tr = t_();
  sheet.clearContents();
  sheet.setRightToLeft(tr.rtl);
  sheet.appendRow(tr.metaHeaders);
  sheet.appendRow([tr.metaLabels[0], status]);
  sheet.appendRow([tr.metaLabels[1], new Date().toLocaleString(getLang_() === 'he' ? 'he-IL' : 'en-US')]);
  sheet.appendRow([tr.metaLabels[2], state.totalScanned]);
  sheet.appendRow([tr.metaLabels[3], formatMB_(state.totalBytes)]);
  sheet.appendRow([tr.metaLabels[4], dupCount]);
  sheet.appendRow([tr.metaLabels[5], formatMB_(dupBytes)]);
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

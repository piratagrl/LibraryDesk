/**
 * National Read a Book Day — Google Apps Script Backend (Bound to Google Sheet)
 *
 * 100% Self-Contained Corporate Deployment Setup:
 * 1. Open your Google Spreadsheet -> Extensions -> Apps Script.
 * 2. Paste this file into Code.gs.
 * 3. Create HTML file "index" and paste index.html (single self-contained file).
 * 4. Create HTML file "construction" and paste construction.html (wrap-up page).
 * 5. Deploy -> New deployment -> Web app:
 *    - Execute as: Me
 *    - Who has access: Anyone within your organization
 *    (Required so Session.getActiveUser().getEmail() identifies coworkers.)
 *
 * Optional preview URL parameter:
 *   Add ?page=construction to the deployed Web App URL to preview the wrap-up screen.
 *
 * Sheet Tabs Created Automatically:
 * - "AppProgress":    UserKey | DisplayName | BestScore | BestStreak | ShiftsCompleted | LastPlayedAt | ProgressJson
 * - "Leaderboard":    EntryId | UserKey | DisplayName | Score | BestStreak | PlayedAt
 * - "SuggestedReads": UserKey | DisplayName | BookTitle | AuthorOrNote | UpdatedAt | IdentityType
 */

var EVENT_LOCK_DATE_ISO = '2028-09-15T00:00:00-07:00'; // Locks on September 15, 2028 (Pacific Time)
var SUGGESTION_BOX_URL =
  'https://script.google.com/a/macros/google.com/s/AKfycbyZtq4Vzcgrn4gGsuVAvfh2LSpX312QdM2vAJjLcwotLBe12-x0smTYUPl7cnsB7HVc/exec';

var APP_PROGRESS_SHEET_NAME = 'AppProgress';
var APP_PROGRESS_HEADERS = [
  'UserKey',
  'DisplayName',
  'BestScore',
  'BestStreak',
  'ShiftsCompleted',
  'LastPlayedAt',
  'ProgressJson',
];

var LEADERBOARD_SHEET_NAME = 'Leaderboard';
var LEADERBOARD_HEADERS = [
  'EntryId',
  'UserKey',
  'DisplayName',
  'Score',
  'BestStreak',
  'PlayedAt',
];

var SUGGESTED_READS_SHEET_NAME = 'SuggestedReads';
var SUGGESTED_READS_HEADERS = [
  'UserKey',
  'DisplayName',
  'BookTitle',
  'AuthorOrNote',
  'UpdatedAt',
  'IdentityType',
];

function isEventLocked_(e) {
  if (
    e &&
    e.parameter &&
    String(e.parameter.page || '').toLowerCase() === 'construction'
  ) {
    return true;
  }
  var lockDate = new Date(EVENT_LOCK_DATE_ISO);
  if (isNaN(lockDate.getTime())) return false;
  return new Date().getTime() >= lockDate.getTime();
}

function doGet(e) {
  if (isEventLocked_(e)) {
    return HtmlService.createHtmlOutputFromFile('construction')
      .setTitle('See You Next Season — National Read a Book Day')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('National Read a Book Day — The Library Desk')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Prevents spreadsheet formula injection when storing user-entered text.
 */
function safeSheetText_(val, maxLen) {
  var str = String(val || '').trim();
  if (maxLen && str.length > maxLen) {
    str = str.slice(0, maxLen);
  }
  if (/^[=+\-@\t\r]/.test(str)) {
    str = "'" + str;
  }
  return str;
}

function getOrCreateSheet_(sheetName, headers, colWidths) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error('This script must be bound to a Google Spreadsheet.');
  }

  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    sheet.setFrozenRows(1);
    if (colWidths && colWidths.length === headers.length) {
      for (var i = 0; i < colWidths.length; i++) {
        sheet.setColumnWidth(i + 1, colWidths[i]);
      }
    }
  }
  return sheet;
}

function getOrCreateAppProgressSheet_() {
  return getOrCreateSheet_(
    APP_PROGRESS_SHEET_NAME,
    APP_PROGRESS_HEADERS,
    [220, 180, 110, 110, 130, 190, 280]
  );
}

function getOrCreateLeaderboardSheet_() {
  return getOrCreateSheet_(
    LEADERBOARD_SHEET_NAME,
    LEADERBOARD_HEADERS,
    [180, 220, 180, 100, 100, 190]
  );
}

function getOrCreateSuggestedReadsSheet_() {
  return getOrCreateSheet_(
    SUGGESTED_READS_SHEET_NAME,
    SUGGESTED_READS_HEADERS,
    [220, 180, 260, 340, 190, 110]
  );
}

function getSafeActiveUserEmail_() {
  try {
    var email = Session.getActiveUser().getEmail();
    return email ? String(email).trim().toLowerCase() : '';
  } catch (err) {
    return '';
  }
}

function normalizeNameKey_(name) {
  return (
    'name:' +
    String(name || '')
      .trim()
      .toLowerCase()
      .replace(/\s+/g, ' ')
  );
}

function emailToDisplayName_(email) {
  if (!email) return 'Anonymous Reader';
  var local = String(email).split('@')[0] || 'Reader';
  return local
    .replace(/[._-]+/g, ' ')
    .replace(/\b\w/g, function (char) {
      return char.toUpperCase();
    })
    .trim();
}

function parseJsonSafe_(raw) {
  if (!raw) return null;
  try {
    var parsed = JSON.parse(String(raw));
    return parsed && typeof parsed === 'object' ? parsed : null;
  } catch (err) {
    return null;
  }
}

/**
 * Loads all saved picks from SuggestedReads.
 * Identifies the current user by Session email (works across any computer)
 * or by normalized nickname when running anonymously.
 */
function getSuggestedReadsBoard(nicknameFallback) {
  var sheet = getOrCreateSuggestedReadsSheet_();
  var activeEmail = getSafeActiveUserEmail_();
  var isAnonymous = !activeEmail;
  var cleanNick = String(nicknameFallback || '').trim();
  var currentUserKey = activeEmail
    ? activeEmail
    : cleanNick
    ? normalizeNameKey_(cleanNick)
    : '';

  var lastRow = sheet.getLastRow();
  var entries = [];
  var myEntry = null;

  if (lastRow >= 2) {
    var values = sheet
      .getRange(2, 1, lastRow - 1, SUGGESTED_READS_HEADERS.length)
      .getValues();

    for (var i = 0; i < values.length; i++) {
      var row = values[i];
      var userKey = String(row[0] || '').trim();
      var displayName = String(row[1] || '').trim() || 'Reader';
      var bookTitle = String(row[2] || '').trim();
      var authorOrNote = String(row[3] || '').trim();
      var rawDate = row[4];
      var updatedAt =
        rawDate instanceof Date
          ? rawDate.toISOString()
          : String(rawDate || '').trim();

      if (!userKey || !bookTitle) continue;

      var isCurrentUser = Boolean(currentUserKey && userKey === currentUserKey);
      var entry = {
        userKey: userKey,
        displayName: displayName,
        bookTitle: bookTitle,
        authorOrNote: authorOrNote,
        updatedAt: updatedAt,
        isCurrentUser: isCurrentUser,
      };
      entries.push(entry);
      if (isCurrentUser) {
        myEntry = entry;
      }
    }
  }

  entries.sort(function (a, b) {
    var timeA = a.updatedAt ? new Date(a.updatedAt).getTime() : 0;
    var timeB = b.updatedAt ? new Date(b.updatedAt).getTime() : 0;
    return timeB - timeA;
  });

  return {
    entries: entries,
    activeEmail: activeEmail,
    isAnonymous: isAnonymous,
    myEntry: myEntry,
  };
}

/**
 * Inserts or overwrites the current user's single row in SuggestedReads.
 * Uses LockService to prevent collisions across 300+ simultaneous users.
 */
function saveSuggestedRead(payload) {
  var safePayload = payload || {};
  var rawTitle = String(safePayload.bookTitle || '').trim().slice(0, 120);
  var rawAuthorOrNote = String(safePayload.authorOrNote || '').trim().slice(0, 220);

  if (!rawTitle) {
    throw new Error('Please enter a book title before saving.');
  }

  var activeEmail = getSafeActiveUserEmail_();
  var isAnonymous = !activeEmail;
  var rawName = String(safePayload.displayName || '').trim().slice(0, 60);

  if (isAnonymous && !rawName) {
    throw new Error('Please enter your name or nickname.');
  }

  var userKey = activeEmail || normalizeNameKey_(rawName);
  var displayName = rawName || 'Reader';

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    var sheet = getOrCreateSuggestedReadsSheet_();
    var lastRow = sheet.getLastRow();
    var targetRowIndex = -1;

    if (lastRow >= 2) {
      var keys = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
      for (var i = 0; i < keys.length; i++) {
        if (String(keys[i][0] || '').trim() === userKey) {
          targetRowIndex = i + 2;
          break;
        }
      }
    }

    var rowData = [
      userKey,
      safeSheetText_(displayName, 60),
      safeSheetText_(rawTitle, 120),
      safeSheetText_(rawAuthorOrNote, 220),
      new Date().toISOString(),
      isAnonymous ? 'anonymous' : 'email',
    ];

    if (targetRowIndex > 0) {
      sheet.getRange(targetRowIndex, 1, 1, rowData.length).setValues([rowData]);
    } else {
      sheet.appendRow(rowData);
    }

    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }

  return getSuggestedReadsBoard(isAnonymous ? rawName : '');
}

/**
 * Loads the active signed-in user's full progress record from AppProgress.
 */
function getAppProgress() {
  var activeEmail = getSafeActiveUserEmail_();
  if (!activeEmail) {
    return {
      displayName: '',
      bestScore: 0,
      bestStreak: 0,
      shiftsCompleted: 0,
      progress: null,
      activeEmail: '',
    };
  }

  var sheet = getOrCreateAppProgressSheet_();
  var lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    var values = sheet
      .getRange(2, 1, lastRow - 1, APP_PROGRESS_HEADERS.length)
      .getValues();
    for (var i = 0; i < values.length; i++) {
      if (String(values[i][0] || '').trim() === activeEmail) {
        return {
          displayName: String(values[i][1] || '').trim(),
          bestScore: Number(values[i][2]) || 0,
          bestStreak: Number(values[i][3]) || 0,
          shiftsCompleted: Number(values[i][4]) || 0,
          lastPlayedAt:
            values[i][5] instanceof Date
              ? values[i][5].toISOString()
              : String(values[i][5] || '').trim(),
          progress: parseJsonSafe_(values[i][6]),
          activeEmail: activeEmail,
        };
      }
    }
  }

  return {
    displayName: '',
    bestScore: 0,
    bestStreak: 0,
    shiftsCompleted: 0,
    progress: null,
    activeEmail: activeEmail,
  };
}

/**
 * Backwards-compatible alias returning the active user's record from AppProgress.
 */
function getPlayerRecord() {
  var rec = getAppProgress();
  return {
    bestScore: rec.bestScore,
    bestStreak: rec.bestStreak,
    shiftsCompleted: rec.shiftsCompleted,
    activeEmail: rec.activeEmail,
  };
}

/**
 * Saves arbitrary player progress JSON into AppProgress for the signed-in user.
 * Protected by LockService.getScriptLock() for 300+ concurrent users.
 */
function saveAppProgress(progressObj, displayName) {
  var activeEmail = getSafeActiveUserEmail_();
  if (!activeEmail) {
    return { saved: false, activeEmail: '' };
  }

  var serialized = '';
  try {
    serialized = JSON.stringify(progressObj || {});
    if (serialized.length > 45000) {
      serialized = serialized.slice(0, 45000);
    }
  } catch (err) {
    serialized = '{}';
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    var sheet = getOrCreateAppProgressSheet_();
    var lastRow = sheet.getLastRow();
    var targetRowIndex = -1;
    var existingName = '';
    var existingScore = 0;
    var existingStreak = 0;
    var existingShifts = 0;

    if (lastRow >= 2) {
      var values = sheet
        .getRange(2, 1, lastRow - 1, APP_PROGRESS_HEADERS.length)
        .getValues();
      for (var i = 0; i < values.length; i++) {
        if (String(values[i][0] || '').trim() === activeEmail) {
          targetRowIndex = i + 2;
          existingName = String(values[i][1] || '').trim();
          existingScore = Number(values[i][2]) || 0;
          existingStreak = Number(values[i][3]) || 0;
          existingShifts = Number(values[i][4]) || 0;
          break;
        }
      }
    }

    var safeName = safeSheetText_(displayName || existingName || '', 60);
    var rowData = [
      activeEmail,
      safeName,
      existingScore,
      existingStreak,
      existingShifts,
      new Date().toISOString(),
      safeSheetText_(serialized, 45000),
    ];

    if (targetRowIndex > 0) {
      sheet.getRange(targetRowIndex, 1, 1, rowData.length).setValues([rowData]);
    } else {
      sheet.appendRow(rowData);
    }

    SpreadsheetApp.flush();
    return { saved: true, activeEmail: activeEmail };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Returns every completed shift score from Leaderboard ranked by Score (desc),
 * then BestStreak (desc), then most recent PlayedAt.
 */
function getLeaderboard() {
  var activeEmail = getSafeActiveUserEmail_();
  var sheet = getOrCreateLeaderboardSheet_();
  var lastRow = sheet.getLastRow();
  var entries = [];

  if (lastRow >= 2) {
    var values = sheet
      .getRange(2, 1, lastRow - 1, LEADERBOARD_HEADERS.length)
      .getValues();
    for (var i = 0; i < values.length; i++) {
      var row = values[i];
      var entryId = String(row[0] || '').trim() || 'row-' + (i + 2);
      var userKey = String(row[1] || '').trim();
      var displayName = String(row[2] || '').trim();
      var score = Number(row[3]) || 0;
      var bestStreak = Number(row[4]) || 0;
      var rawDate = row[5];
      var lastPlayedAt =
        rawDate instanceof Date
          ? rawDate.toISOString()
          : String(rawDate || '').trim();

      if (!displayName) continue;

      entries.push({
        entryId: entryId,
        userKey: userKey,
        displayName: displayName,
        bestScore: score,
        bestStreak: bestStreak,
        lastPlayedAt: lastPlayedAt,
        isCurrentUser: Boolean(activeEmail && userKey === activeEmail),
      });
    }
  }

  entries.sort(function (a, b) {
    if (b.bestScore !== a.bestScore) return b.bestScore - a.bestScore;
    if (b.bestStreak !== a.bestStreak) return b.bestStreak - a.bestStreak;
    var timeA = a.lastPlayedAt ? new Date(a.lastPlayedAt).getTime() : 0;
    var timeB = b.lastPlayedAt ? new Date(b.lastPlayedAt).getTime() : 0;
    return timeB - timeA;
  });

  return {
    entries: entries,
    activeEmail: activeEmail,
  };
}

/**
 * Saves a completed shift score to AppProgress for the signed-in user.
 * Protected by LockService.getScriptLock() to prevent simultaneous save collisions.
 */
function recordShiftScore(score, bestStreak, displayName, progressObj) {
  var activeEmail = getSafeActiveUserEmail_();
  var cleanName = String(displayName || '').trim().slice(0, 60);
  var userKey = activeEmail || (cleanName ? normalizeNameKey_(cleanName) : '');
  var safeScore = Math.max(0, Number(score) || 0);
  var safeStreak = Math.max(0, Number(bestStreak) || 0);

  if (!userKey) {
    return { bestScore: safeScore, bestStreak: safeStreak, isNewBest: false };
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    var sheet = getOrCreateAppProgressSheet_();
    var lastRow = sheet.getLastRow();
    var targetRowIndex = -1;
    var existingName = '';
    var existingScore = 0;
    var existingStreak = 0;
    var existingShifts = 0;
    var existingJson = '';

    if (lastRow >= 2) {
      var values = sheet
        .getRange(2, 1, lastRow - 1, APP_PROGRESS_HEADERS.length)
        .getValues();
      for (var i = 0; i < values.length; i++) {
        if (String(values[i][0] || '').trim() === userKey) {
          targetRowIndex = i + 2;
          existingName = String(values[i][1] || '').trim();
          existingScore = Number(values[i][2]) || 0;
          existingStreak = Number(values[i][3]) || 0;
          existingShifts = Number(values[i][4]) || 0;
          existingJson = String(values[i][6] || '');
          break;
        }
      }
    }

    var safeName = safeSheetText_(cleanName || existingName || '', 60);
    var isNewBest = safeScore > existingScore;
    var nextScore = Math.max(existingScore, safeScore);
    var nextStreak = Math.max(existingStreak, safeStreak);
    var nextShifts = existingShifts + 1;
    var nextJson = existingJson;

    if (progressObj !== undefined && progressObj !== null) {
      try {
        nextJson = JSON.stringify(progressObj);
      } catch (err) {
        nextJson = existingJson;
      }
    }

    var rowData = [
      userKey,
      safeName,
      nextScore,
      nextStreak,
      nextShifts,
      new Date().toISOString(),
      safeSheetText_(nextJson, 45000),
    ];

    if (targetRowIndex > 0) {
      sheet.getRange(targetRowIndex, 1, 1, rowData.length).setValues([rowData]);
    } else {
      sheet.appendRow(rowData);
    }

    // Append every completed named shift as its own leaderboard row
    if (safeName) {
      var lbSheet = getOrCreateLeaderboardSheet_();
      var entryId =
        'lb-' +
        new Date().getTime() +
        '-' +
        Math.floor(Math.random() * 100000);
      lbSheet.appendRow([
        entryId,
        userKey,
        safeName,
        safeScore,
        safeStreak,
        new Date().toISOString(),
      ]);
    }

    SpreadsheetApp.flush();
    return {
      bestScore: nextScore,
      bestStreak: nextStreak,
      shiftsCompleted: nextShifts,
      isNewBest: isNewBest,
    };
  } finally {
    lock.releaseLock();
  }
}

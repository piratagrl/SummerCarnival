/**
 * Summer Night Carnival - Google Apps Script + Google Sheets Backend
 *
 * SETUP:
 * 1. Open your Google Sheet -> Extensions -> Apps Script, and paste this into Code.gs
 *    (OR paste a specific Sheet ID into SPREADSHEET_ID below if deploying standalone).
 * 2. Paste index.html into an HTML file named "index" and construction.html into
 *    an HTML file named "construction" in the same Apps Script project.
 * 3. Run "setupCarnivalSpreadsheet" once in the Apps Script editor (or deploy & authorize)
 *    to grant Google Sheets permission and create the "Carnival Players" & "Activity Log" tabs.
 * 4. Deploy -> New deployment -> Web app -> Execute as: "User accessing the web app"
 *    (so each coworker's Google email is automatically verified against the spreadsheet
 *    no matter which computer they log into).
 *    Every time you update Code.gs, index.html, or construction.html, publish a New version
 *    under Manage deployments.
 */

// Optional: Paste a Google Sheet ID here if this script is NOT bound to a Google Sheet.
// Leave empty ('') when using Extensions -> Apps Script inside your Google Sheet.
var SPREADSHEET_ID = '';

var PLAYERS_SHEET_NAME = 'Carnival Players';
var LOG_SHEET_NAME = 'Activity Log';
var SAVED_SHEET_ID_PROP = 'CARNIVAL_SPREADSHEET_ID';
var MIGRATED_LEGACY_PROP = 'CARNIVAL_MIGRATED_TO_SHEET_V1';

var WALDO_BONUS_TICKETS = 100;
var LOCK_DATE_STR = '2027-08-01';

var PLAYERS_HEADERS = [
  'User ID',
  'Coworker Name',
  'Email',
  'Current Tickets',
  'Lifetime Tickets',
  'Games Played',
  'Unlocked Prizes',
  'Prizes Count',
  'Found Waldo',
  'Found Waldo At',
  'Squirt High Score',
  'Milk High Score',
  'Ice Cream High Score',
  'Popcorn High Score',
  'Last Updated'
];

var LOG_HEADERS = [
  'Timestamp',
  'User ID',
  'Coworker Name',
  'Event Type',
  'Detail',
  'Score',
  'Tickets Change',
  'Current Tickets'
];

var PRIZE_CATALOG = [
  { id: 'rubber_chicken', name: 'Rubber Chicken', cost: 30, special: false },
  { id: 'whoopee_cushion', name: 'Whoopee Cushion', cost: 45, special: false },
  { id: 'yoyo', name: 'Glow-in-the-Dark Yo-Yo', cost: 55, special: false },
  { id: 'goldfish_bag', name: 'Goldfish in a Bag', cost: 60, special: false },
  { id: 'snow_cone', name: 'Neon Snow Cone', cost: 75, special: false },
  { id: 'kazoo_kit', name: 'Golden Kazoo Kit', cost: 90, special: false },
  { id: 'cotton_candy_lamp', name: 'Cotton Candy Lamp', cost: 110, special: false },
  { id: 'pink_bear', name: 'Giant Pink Bear', cost: 120, special: false },
  { id: 'mini_ferris', name: 'Mini Ferris Wheel', cost: 160, special: false },
  { id: 'eagle_eye_trophy', name: 'Eagle Eye Waldo Trophy', cost: null, special: true }
];

var VALID_GAMES = {
  squirt: 'Clown Squirt Gun Race',
  milk: 'Milk Bottle Ball Bounce',
  icecream: 'Ice Cream Cone Stacker',
  popcorn: 'Popcorn Tetris'
};

/**
 * Adds a custom menu inside Google Sheets when bound to a spreadsheet.
 */
function onOpen() {
  try {
    SpreadsheetApp.getUi()
      .createMenu('Summer Night Carnival')
      .addItem('Initialize / Repair Carnival Tabs', 'setupCarnivalSpreadsheet')
      .addToUi();
  } catch (err) {
    // Ignore when triggered outside Spreadsheet UI
  }
}

/**
 * Returns true on or after August 1, 2027 (locks the carnival and displays construction.html).
 */
function isCarnivalLocked_() {
  var tz = Session.getScriptTimeZone() || 'America/Los_Angeles';
  var todayStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  return todayStr >= LOCK_DATE_STR;
}

/**
 * Serves the self-contained Summer Night Carnival web app,
 * or construction.html starting on August 1, 2027.
 */
function doGet(e) {
  var locked = isCarnivalLocked_();
  var fileName = locked ? 'construction' : 'index';
  var title = locked
    ? 'Summer Night Carnival — Under Construction'
    : 'Summer Night Carnival';

  return HtmlService.createHtmlOutputFromFile(fileName)
    .setTitle(title)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * Run this once from the Apps Script editor (or Google Sheets menu) to verify
 * Sheets authorization and create the formatted Carnival tabs immediately.
 */
function setupCarnivalSpreadsheet() {
  var lock = acquireLock_();
  try {
    var sheets = ensureCarnivalSheets_();
    SpreadsheetApp.flush();
    return {
      spreadsheetId: sheets.ss.getId(),
      spreadsheetUrl: sheets.ss.getUrl(),
      playersSheet: sheets.playersSheet.getName(),
      logSheet: sheets.logSheet.getName()
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Opens the target Google Spreadsheet:
 * 1. Explicit SPREADSHEET_ID constant if configured
 * 2. Active bound spreadsheet (Extensions -> Apps Script)
 * 3. Previously auto-created spreadsheet stored in ScriptProperties
 * 4. Creates a new Google Spreadsheet automatically as fallback
 */
function getCarnivalSpreadsheet_() {
  var explicitId = String(SPREADSHEET_ID || '').trim();
  if (explicitId) {
    return SpreadsheetApp.openById(explicitId);
  }

  var active = null;
  try {
    active = SpreadsheetApp.getActiveSpreadsheet();
  } catch (err) {
    active = null;
  }
  if (active) {
    return active;
  }

  var props = PropertiesService.getScriptProperties();
  var savedId = String(props.getProperty(SAVED_SHEET_ID_PROP) || '').trim();
  if (savedId) {
    try {
      return SpreadsheetApp.openById(savedId);
    } catch (err2) {
      // Saved sheet deleted or inaccessible; create a fresh one below
    }
  }

  var created = SpreadsheetApp.create('Summer Night Carnival - Scores & Prizes');
  props.setProperty(SAVED_SHEET_ID_PROP, created.getId());
  return created;
}

/**
 * Ensures both "Carnival Players" and "Activity Log" tabs exist with proper headers.
 */
function ensureCarnivalSheets_() {
  var ss = getCarnivalSpreadsheet_();

  var playersSheet = ss.getSheetByName(PLAYERS_SHEET_NAME);
  var createdPlayersSheet = false;
  if (!playersSheet) {
    playersSheet = ss.insertSheet(PLAYERS_SHEET_NAME);
    createdPlayersSheet = true;
  }
  ensureSheetHeaders_(playersSheet, PLAYERS_HEADERS, '#9c2b25', [
    180, 160, 200, 120, 120, 110, 240, 100, 100, 175, 130, 130, 145, 135, 175
  ]);

  var logSheet = ss.getSheetByName(LOG_SHEET_NAME);
  if (!logSheet) {
    logSheet = ss.insertSheet(LOG_SHEET_NAME);
  }
  ensureSheetHeaders_(logSheet, LOG_HEADERS, '#1f2544', [
    175, 170, 150, 130, 290, 80, 115, 120
  ]);

  if (createdPlayersSheet || playersSheet.getLastRow() <= 1) {
    migrateLegacyPropsToSheetIfNeeded_(playersSheet);
  }

  return {
    ss: ss,
    playersSheet: playersSheet,
    logSheet: logSheet
  };
}

/**
 * Initializes header formatting if row 1 is empty or missing headers.
 */
function ensureSheetHeaders_(sheet, headers, headerBg, colWidths) {
  var lastRow = sheet.getLastRow();
  var needsHeader = lastRow === 0;
  if (!needsHeader) {
    var existing = sheet.getRange(1, 1, 1, headers.length).getValues()[0];
    if (String(existing[0] || '').trim() !== headers[0]) {
      needsHeader = true;
    }
  }

  if (needsHeader) {
    var headerRange = sheet.getRange(1, 1, 1, headers.length);
    headerRange.setValues([headers]);
    headerRange.setFontWeight('bold');
    headerRange.setBackground(headerBg);
    headerRange.setFontColor('#faf3e3');
    headerRange.setHorizontalAlignment('center');
    sheet.setFrozenRows(1);
    if (Array.isArray(colWidths)) {
      for (var c = 0; c < colWidths.length; c++) {
        sheet.setColumnWidth(c + 1, colWidths[c]);
      }
    }
  }
}

/**
 * One-time migration of any older ScriptProperties profiles into Google Sheets.
 */
function migrateLegacyPropsToSheetIfNeeded_(playersSheet) {
  var props = PropertiesService.getScriptProperties();
  if (props.getProperty(MIGRATED_LEGACY_PROP) === 'true') {
    return;
  }

  var allProps = props.getProperties();
  var migratedRows = [];
  Object.keys(allProps).forEach(function(key) {
    if (key.indexOf('CARNIVAL_USER_V1_') !== 0) return;
    try {
      var parsed = JSON.parse(allProps[key]);
      if (!parsed || !parsed.id) return;
      var profile = normalizeProfileObject_(parsed);
      migratedRows.push(profileToSheetRow_(profile));
    } catch (err) {
      // Ignore malformed legacy entry
    }
  });

  if (migratedRows.length > 0) {
    playersSheet.getRange(playersSheet.getLastRow() + 1, 1, migratedRows.length, PLAYERS_HEADERS.length).setValues(migratedRows);
  }
  props.setProperty(MIGRATED_LEGACY_PROP, 'true');
}

/**
 * Acquires ScriptLock safely without cryptic timeouts.
 */
function acquireLock_() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    throw new Error('Carnival spreadsheet is busy, please try again in a moment.');
  }
  return lock;
}

/**
 * Verifies the accessing user's Google account email automatically.
 * Used directly against the "Carnival Players" spreadsheet on every computer.
 */
function getVerifiedIdentity_() {
  var rawEmail = '';
  try {
    rawEmail = Session.getActiveUser().getEmail() || '';
  } catch (err) {
    rawEmail = '';
  }
  rawEmail = String(rawEmail).trim();

  if (!rawEmail || rawEmail.indexOf('@') === -1) {
    throw new Error(
      'Unable to verify your Google account email. In Apps Script Web App deployment settings, set "Execute as" to "User accessing the web app" and publish a new version.'
    );
  }

  var lowerEmail = rawEmail.toLowerCase();
  return {
    id: lowerEmail,
    email: lowerEmail,
    displayName: formatNameFromEmail_(lowerEmail)
  };
}

function slugifyName_(name) {
  var slug = String(name || '')
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, '_')
    .replace(/^_+|_+$/g, '');
  return slug || 'player';
}

/**
 * Converts "jane.doe@company.com" -> "Jane Doe".
 */
function formatNameFromEmail_(email) {
  try {
    var localPart = String(email).split('@')[0] || '';
    localPart = localPart.split('+')[0];
    var parts = localPart.split(/[._-]+/).filter(function(p) {
      return p.length > 0;
    });
    if (parts.length === 0) {
      return 'Carnival Player';
    }
    return parts.map(function(word) {
      return word.charAt(0).toUpperCase() + word.slice(1).toLowerCase();
    }).join(' ');
  } catch (err) {
    return 'Carnival Player';
  }
}

/**
 * Creates a default profile object for a coworker.
 */
function createDefaultUserProfile_(identity) {
  return {
    id: identity.id,
    name: identity.displayName || 'Carnival Player',
    email: identity.email || '',
    tickets: 0,
    lifetimeTickets: 0,
    gamesPlayed: 0,
    unlockedPrizes: [],
    foundWaldo: false,
    foundWaldoAt: null,
    highScores: {
      squirt: 0,
      milk: 0,
      icecream: 0,
      popcorn: 0
    },
    updatedAt: new Date().toISOString()
  };
}

function normalizeProfileObject_(parsed) {
  var unlocked = [];
  if (Array.isArray(parsed.unlockedPrizes)) {
    unlocked = parsed.unlockedPrizes.filter(function(item) { return typeof item === 'string' && item.trim().length > 0; });
  }
  var tickets = Math.max(0, parseInt(parsed.tickets, 10) || 0);
  var lifetime = Math.max(tickets, parseInt(parsed.lifetimeTickets, 10) || 0);
  return {
    id: String(parsed.id || ''),
    name: String(parsed.name || 'Carnival Player'),
    email: String(parsed.email || ''),
    tickets: tickets,
    lifetimeTickets: lifetime,
    gamesPlayed: Math.max(0, parseInt(parsed.gamesPlayed, 10) || 0),
    unlockedPrizes: unlocked,
    foundWaldo: Boolean(parsed.foundWaldo),
    foundWaldoAt: parsed.foundWaldoAt ? String(parsed.foundWaldoAt) : null,
    highScores: {
      squirt: Math.max(0, parseInt(parsed.highScores && parsed.highScores.squirt, 10) || 0),
      milk: Math.max(0, parseInt(parsed.highScores && parsed.highScores.milk, 10) || 0),
      icecream: Math.max(0, parseInt(parsed.highScores && parsed.highScores.icecream, 10) || 0),
      popcorn: Math.max(0, parseInt(parsed.highScores && parsed.highScores.popcorn, 10) || 0)
    },
    updatedAt: parsed.updatedAt ? String(parsed.updatedAt) : new Date().toISOString()
  };
}

function parseUnlockedPrizesCell_(cellValue) {
  var raw = String(cellValue || '').trim();
  if (!raw) return [];
  if (raw.charAt(0) === '[') {
    try {
      var arr = JSON.parse(raw);
      if (Array.isArray(arr)) {
        return arr.map(function(s) { return String(s).trim(); }).filter(function(s) { return s.length > 0; });
      }
    } catch (err) {
      // Fall through to comma split
    }
  }
  return raw.split(',').map(function(s) { return s.trim(); }).filter(function(s) { return s.length > 0; });
}

function sheetRowToProfile_(row) {
  var unlocked = parseUnlockedPrizesCell_(row[6]);
  var tickets = Math.max(0, parseInt(row[3], 10) || 0);
  var lifetime = Math.max(tickets, parseInt(row[4], 10) || 0);
  var waldoRaw = row[8];
  var foundWaldo = waldoRaw === true || String(waldoRaw).toUpperCase() === 'TRUE' || String(waldoRaw).toUpperCase() === 'YES';

  return {
    id: String(row[0] || '').trim(),
    name: String(row[1] || 'Carnival Player').trim(),
    email: String(row[2] || '').trim(),
    tickets: tickets,
    lifetimeTickets: lifetime,
    gamesPlayed: Math.max(0, parseInt(row[5], 10) || 0),
    unlockedPrizes: unlocked,
    foundWaldo: foundWaldo,
    foundWaldoAt: row[9] ? String(row[9]).trim() : null,
    highScores: {
      squirt: Math.max(0, parseInt(row[10], 10) || 0),
      milk: Math.max(0, parseInt(row[11], 10) || 0),
      icecream: Math.max(0, parseInt(row[12], 10) || 0),
      popcorn: Math.max(0, parseInt(row[13], 10) || 0)
    },
    updatedAt: row[14] ? String(row[14]).trim() : new Date().toISOString()
  };
}

function profileToSheetRow_(profile) {
  var unlocked = Array.isArray(profile.unlockedPrizes) ? profile.unlockedPrizes : [];
  return [
    String(profile.id || ''),
    String(profile.name || 'Carnival Player'),
    String(profile.email || ''),
    Number(profile.tickets) || 0,
    Number(profile.lifetimeTickets) || 0,
    Number(profile.gamesPlayed) || 0,
    unlocked.join(', '),
    unlocked.length,
    Boolean(profile.foundWaldo),
    profile.foundWaldoAt ? String(profile.foundWaldoAt) : '',
    Number(profile.highScores && profile.highScores.squirt) || 0,
    Number(profile.highScores && profile.highScores.milk) || 0,
    Number(profile.highScores && profile.highScores.icecream) || 0,
    Number(profile.highScores && profile.highScores.popcorn) || 0,
    String(profile.updatedAt || new Date().toISOString())
  ];
}

/**
 * Reads all player rows from "Carnival Players".
 */
function readAllPlayersFromSheet_(playersSheet) {
  var lastRow = playersSheet.getLastRow();
  if (lastRow <= 1) {
    return [];
  }
  var values = playersSheet.getRange(2, 1, lastRow - 1, PLAYERS_HEADERS.length).getValues();
  var list = [];
  for (var i = 0; i < values.length; i++) {
    var rowId = String(values[i][0] || '').trim();
    var rowName = String(values[i][1] || '').trim();
    if (!rowId && !rowName) continue;
    var profile = sheetRowToProfile_(values[i]);
    if (!profile.id && profile.name) {
      profile.id = 'player_' + slugifyName_(profile.name);
    }
    list.push({
      rowNumber: i + 2,
      profile: profile
    });
  }
  return list;
}

/**
 * Verifies a coworker's row in "Carnival Players" by Email or User ID.
 */
function findPlayerRecord_(records, identity) {
  var targetEmail = String(identity.email || identity.id || '').toLowerCase().trim();
  if (!targetEmail) return null;

  var i;
  for (i = 0; i < records.length; i++) {
    if (records[i].profile.email && records[i].profile.email.toLowerCase().trim() === targetEmail) {
      return records[i];
    }
  }
  for (i = 0; i < records.length; i++) {
    if (records[i].profile.id && records[i].profile.id.toLowerCase().trim() === targetEmail) {
      return records[i];
    }
  }
  return null;
}

/**
 * Writes or appends a player's profile row to "Carnival Players" and flushes immediately.
 */
function upsertPlayerInSheet_(playersSheet, records, existingRecord, profile) {
  profile.updatedAt = new Date().toISOString();
  var rowValues = profileToSheetRow_(profile);

  if (existingRecord) {
    playersSheet.getRange(existingRecord.rowNumber, 1, 1, PLAYERS_HEADERS.length).setValues([rowValues]);
    existingRecord.profile = profile;
  } else {
    var nextRow = Math.max(2, playersSheet.getLastRow() + 1);
    playersSheet.getRange(nextRow, 1, 1, PLAYERS_HEADERS.length).setValues([rowValues]);
    records.push({ rowNumber: nextRow, profile: profile });
  }
}

/**
 * Appends a human-readable activity entry to "Activity Log".
 */
function appendActivityLog_(logSheet, profile, eventType, detail, score, ticketsDelta) {
  var entry = [
    new Date().toISOString(),
    String(profile.id || ''),
    String(profile.name || 'Carnival Player'),
    String(eventType || ''),
    String(detail || ''),
    score === null || score === undefined ? '' : Number(score),
    ticketsDelta === null || ticketsDelta === undefined ? 0 : Number(ticketsDelta),
    Number(profile.tickets) || 0
  ];
  logSheet.appendRow(entry);
}

/**
 * Formats the shared office leaderboard and player directory from Sheet rows.
 */
function buildLeaderboardResponse_(records, currentUserId) {
  var entries = records.map(function(rec) {
    return rec.profile;
  });

  var byTickets = entries.slice().sort(function(a, b) {
    var diff = (b.lifetimeTickets || 0) - (a.lifetimeTickets || 0);
    if (diff !== 0) return diff;
    return (b.unlockedPrizes ? b.unlockedPrizes.length : 0) - (a.unlockedPrizes ? a.unlockedPrizes.length : 0);
  }).slice(0, 50).map(function(entry) {
    return {
      id: String(entry.id || ''),
      name: String(entry.name || 'Carnival Player'),
      lifetimeTickets: Number(entry.lifetimeTickets) || 0,
      currentTickets: Number(entry.tickets) || 0,
      unlockedCount: entry.unlockedPrizes ? entry.unlockedPrizes.length : 0,
      foundWaldo: Boolean(entry.foundWaldo),
      isCurrentUser: Boolean(currentUserId && entry.id === currentUserId)
    };
  });

  var gameIds = ['squirt', 'milk', 'icecream', 'popcorn'];
  var byGame = {};
  gameIds.forEach(function(gId) {
    byGame[gId] = entries
      .filter(function(entry) {
        return entry.highScores && (entry.highScores[gId] || 0) > 0;
      })
      .sort(function(a, b) {
        return (b.highScores[gId] || 0) - (a.highScores[gId] || 0);
      })
      .slice(0, 30)
      .map(function(entry) {
        return {
          id: String(entry.id || ''),
          name: String(entry.name || 'Carnival Player'),
          score: Number(entry.highScores[gId]) || 0,
          isCurrentUser: Boolean(currentUserId && entry.id === currentUserId)
        };
      });
  });

  var waldoFinders = entries
    .filter(function(entry) {
      return Boolean(entry.foundWaldo);
    })
    .sort(function(a, b) {
      var ta = a.foundWaldoAt ? new Date(a.foundWaldoAt).getTime() : Number.MAX_SAFE_INTEGER;
      var tb = b.foundWaldoAt ? new Date(b.foundWaldoAt).getTime() : Number.MAX_SAFE_INTEGER;
      return ta - tb;
    })
    .map(function(entry) {
      return {
        id: String(entry.id || ''),
        name: String(entry.name || 'Carnival Player'),
        foundWaldoAt: entry.foundWaldoAt ? String(entry.foundWaldoAt) : null,
        isCurrentUser: Boolean(currentUserId && entry.id === currentUserId)
      };
    });

  return {
    byTickets: byTickets,
    byGame: byGame,
    waldoFinders: waldoFinders,
    totalPlayers: entries.length
  };
}

/**
 * Initial payload called on app load.
 * Automatically verifies the accessing user's Google email against the "Carnival Players" sheet
 * and loads (or initializes) their saved tickets, prizes, and scores.
 */
function getInitialState() {
  var identity = getVerifiedIdentity_();
  var lock = acquireLock_();
  try {
    var sheets = ensureCarnivalSheets_();
    var records = readAllPlayersFromSheet_(sheets.playersSheet);

    var match = findPlayerRecord_(records, identity);
    var profile;
    if (match) {
      profile = match.profile;
      var updated = false;
      if (!profile.email) {
        profile.email = identity.email;
        updated = true;
      }
      if (!profile.id || profile.id.indexOf('@') === -1) {
        profile.id = identity.id;
        updated = true;
      }
      if ((!profile.name || profile.name === 'Carnival Player') && identity.displayName) {
        profile.name = identity.displayName;
        updated = true;
      }
      if (updated) {
        upsertPlayerInSheet_(sheets.playersSheet, records, match, profile);
      }
    } else {
      profile = createDefaultUserProfile_(identity);
      upsertPlayerInSheet_(sheets.playersSheet, records, null, profile);
      appendActivityLog_(sheets.logSheet, profile, 'PLAYER_JOINED', 'Verified email & joined Carnival (' + identity.email + ')', '', 0);
    }

    SpreadsheetApp.flush();
    return {
      user: profile,
      leaderboard: buildLeaderboardResponse_(records, profile.id)
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Saves mini-game score, updates personal best, and awards tickets in Google Sheets.
 */
function recordGameResult(gameId, score, ticketsEarned) {
  if (isCarnivalLocked_()) {
    throw new Error('The Summer Night Carnival wrapped up on August 1, 2027. Refresh for what comes next!');
  }
  if (!VALID_GAMES[gameId]) {
    throw new Error('Invalid mini-game ID: ' + gameId);
  }

  var safeScore = Math.max(0, Math.min(1000000, Math.round(Number(score) || 0)));
  var safeTickets = Math.max(0, Math.min(500, Math.round(Number(ticketsEarned) || 0)));

  var identity = getVerifiedIdentity_();
  var lock = acquireLock_();
  try {
    var sheets = ensureCarnivalSheets_();
    var records = readAllPlayersFromSheet_(sheets.playersSheet);
    var match = findPlayerRecord_(records, identity);
    var profile = match ? match.profile : createDefaultUserProfile_(identity);

    var previousBest = profile.highScores[gameId] || 0;
    var isNewHighScore = safeScore > previousBest;
    if (isNewHighScore) {
      profile.highScores[gameId] = safeScore;
    }

    profile.tickets += safeTickets;
    profile.lifetimeTickets += safeTickets;
    profile.gamesPlayed += 1;

    upsertPlayerInSheet_(sheets.playersSheet, records, match, profile);
    appendActivityLog_(
      sheets.logSheet,
      profile,
      'GAME_PLAYED',
      VALID_GAMES[gameId] + (isNewHighScore ? ' (New Personal Best!)' : ''),
      safeScore,
      safeTickets
    );

    SpreadsheetApp.flush();
    return {
      user: profile,
      leaderboard: buildLeaderboardResponse_(records, profile.id),
      isNewHighScore: isNewHighScore,
      ticketsAdded: safeTickets
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Awards the Eagle Eye trophy and bonus tickets in Google Sheets when Waldo is spotted.
 */
function claimWaldoDiscovery() {
  if (isCarnivalLocked_()) {
    throw new Error('The Summer Night Carnival wrapped up on August 1, 2027. Refresh for what comes next!');
  }
  var identity = getVerifiedIdentity_();
  var lock = acquireLock_();
  try {
    var sheets = ensureCarnivalSheets_();
    var records = readAllPlayersFromSheet_(sheets.playersSheet);
    var match = findPlayerRecord_(records, identity);
    var profile = match ? match.profile : createDefaultUserProfile_(identity);

    if (profile.foundWaldo) {
      if (profile.unlockedPrizes.indexOf('eagle_eye_trophy') === -1) {
        profile.unlockedPrizes.push('eagle_eye_trophy');
        upsertPlayerInSheet_(sheets.playersSheet, records, match, profile);
        SpreadsheetApp.flush();
      }
      return {
        alreadyFound: true,
        bonusTickets: 0,
        user: profile,
        leaderboard: buildLeaderboardResponse_(records, profile.id)
      };
    }

    profile.foundWaldo = true;
    profile.foundWaldoAt = new Date().toISOString();
    profile.tickets += WALDO_BONUS_TICKETS;
    profile.lifetimeTickets += WALDO_BONUS_TICKETS;
    if (profile.unlockedPrizes.indexOf('eagle_eye_trophy') === -1) {
      profile.unlockedPrizes.push('eagle_eye_trophy');
    }

    upsertPlayerInSheet_(sheets.playersSheet, records, match, profile);
    appendActivityLog_(
      sheets.logSheet,
      profile,
      'WALDO_FOUND',
      'Spotted hidden Waldo! Unlocked Eagle Eye Trophy',
      '',
      WALDO_BONUS_TICKETS
    );

    SpreadsheetApp.flush();
    return {
      alreadyFound: false,
      bonusTickets: WALDO_BONUS_TICKETS,
      user: profile,
      leaderboard: buildLeaderboardResponse_(records, profile.id)
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Redeems carnival tickets for a prize on the coworker's Display Shelf in Google Sheets.
 */
function unlockPrize(prizeId) {
  if (isCarnivalLocked_()) {
    return { success: false, error: 'The Summer Night Carnival wrapped up on August 1, 2027. Refresh for what comes next!' };
  }
  var prize = null;
  for (var i = 0; i < PRIZE_CATALOG.length; i++) {
    if (PRIZE_CATALOG[i].id === prizeId) {
      prize = PRIZE_CATALOG[i];
      break;
    }
  }

  if (!prize) {
    return { success: false, error: 'Prize not found.' };
  }
  if (prize.special) {
    return { success: false, error: 'Spot hidden Waldo in the crowd to earn this trophy!' };
  }

  var identity = getVerifiedIdentity_();
  var lock = acquireLock_();
  try {
    var sheets = ensureCarnivalSheets_();
    var records = readAllPlayersFromSheet_(sheets.playersSheet);
    var match = findPlayerRecord_(records, identity);
    var profile = match ? match.profile : createDefaultUserProfile_(identity);

    if (profile.unlockedPrizes.indexOf(prizeId) !== -1) {
      return {
        success: false,
        error: 'You already have this prize on your shelf!',
        user: profile
      };
    }

    if (profile.tickets < prize.cost) {
      return {
        success: false,
        error: 'Need ' + (prize.cost - profile.tickets) + ' more tickets to redeem ' + prize.name + '.',
        user: profile
      };
    }

    profile.tickets -= prize.cost;
    profile.unlockedPrizes.push(prizeId);

    upsertPlayerInSheet_(sheets.playersSheet, records, match, profile);
    appendActivityLog_(
      sheets.logSheet,
      profile,
      'PRIZE_REDEEMED',
      'Redeemed ' + prize.name,
      '',
      -prize.cost
    );

    SpreadsheetApp.flush();
    return {
      success: true,
      prize: prize,
      user: profile,
      leaderboard: buildLeaderboardResponse_(records, profile.id)
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Fetches the latest shared office leaderboard directly from Google Sheets.
 */
function getLeaderboard() {
  var identity = getVerifiedIdentity_();
  var sheets = ensureCarnivalSheets_();
  var records = readAllPlayersFromSheet_(sheets.playersSheet);
  return {
    leaderboard: buildLeaderboardResponse_(records, identity.id)
  };
}

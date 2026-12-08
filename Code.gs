/**
 * Secret Santa's Ornament Gift Gizmo — 100% Standalone Google Sheets & Apps Script App
 *
 * Runs completely inside Google Workspace (Google Sheets + Apps Script Web App)
 * with ZERO external AI services, ZERO external servers, and ZERO localStorage.
 *
 * Files in Apps Script Editor:
 * 1) Code.gs    (this file — 2-tab Google Sheet backend + HtmlService launcher)
 * 2) Index.html (standalone UI bundle built via `npm run build:gas`)
 *
 * Sheet Structure (1 Google Sheet, 2 Tabs):
 * 1) Tab "Ornaments":
 *    gift_id | creator_email | creator_name | reel1_shape | reel2_pattern | reel3_sticker | reel4_topper | reel5_effect | wrap_style | created_at
 * 2) Tab "UserProgress":
 *    user_email | user_name | unwrapped_ids | tree_layout_json
 *
 * Security Model:
 * - Teammates are identified automatically via `Session.getActiveUser().getEmail()`.
 * - Deploy as: Web app -> Execute as: "User accessing the web app" (or "Me" within org) -> Who has access: Everyone in your organization.
 */

var TAB_ORNAMENTS = 'Ornaments';
var TAB_USER_PROGRESS = 'UserProgress';
var TAB_SECRET_ARCADE = 'SecretArcade';
var LOCK_DATE_KEY_ = '2028-01-01';

var ORNAMENT_HEADERS = [
  'gift_id',
  'creator_email',
  'creator_name',
  'reel1_shape',
  'reel2_pattern',
  'reel3_sticker',
  'reel4_topper',
  'reel5_effect',
  'wrap_style',
  'created_at',
];

var PROGRESS_HEADERS = [
  'user_email',
  'user_name',
  'unwrapped_ids',
  'tree_layout_json',
];

var ARCADE_HEADERS = [
  'entry_id',
  'player_email',
  'player_name',
  'score',
  'delivered',
  'total_lit',
  'bullseyes',
  'inflatables_popped',
  'created_at',
];

function setupSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureTab_(ss, TAB_ORNAMENTS, ORNAMENT_HEADERS);
  ensureTab_(ss, TAB_USER_PROGRESS, PROGRESS_HEADERS);
}

function onOpen() {
  try {
    SpreadsheetApp.getUi()
      .createMenu('Holiday Workshop')
      .addItem('Initialize Workshop Tabs', 'setupSheet')
      .addToUi();
  } catch (e) {
    // Non-UI trigger context
  }
}

function ensureTab_(ss, name, headers) {
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function jsonResponse_(payload) {
  return ContentService.createTextOutput(JSON.stringify(payload)).setMimeType(
    ContentService.MimeType.JSON
  );
}

function normalizeEmail_(email) {
  return String(email || '').trim().toLowerCase();
}

function getActiveGoogleEmail_() {
  try {
    return normalizeEmail_(Session.getActiveUser().getEmail());
  } catch (e) {
    return '';
  }
}

function readTable_(sheet, headers) {
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  var values = sheet.getRange(2, 1, lastRow - 1, headers.length).getValues();
  return values
    .filter(function (row) {
      return String(row[0] || '').trim() !== '';
    })
    .map(function (row) {
      var obj = {};
      for (var i = 0; i < headers.length; i++) {
        obj[headers[i]] = row[i] === undefined || row[i] === null ? '' : String(row[i]);
      }
      return obj;
    });
}

function findUserRowIndexByEmail_(sheet, userEmail) {
  var target = normalizeEmail_(userEmail);
  if (!target) return -1;
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;
  var emails = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (var i = 0; i < emails.length; i++) {
    if (normalizeEmail_(emails[i][0]) === target) {
      return i + 2;
    }
  }
  return -1;
}

function parseUnwrappedIds_(raw) {
  if (!raw) return [];
  return String(raw)
    .split(',')
    .map(function (s) {
      return s.trim();
    })
    .filter(Boolean);
}

function parseTreeLayout_(raw) {
  if (!raw) return {};
  try {
    var parsed = JSON.parse(String(raw));
    return parsed && typeof parsed === 'object' ? parsed : {};
  } catch (e) {
    return {};
  }
}

var BUFFER_REEL_1_ = [
  'Round Glass Bauble',
  'Gold Star',
  'Gingerbread Cookie',
  'Ceramic Mug',
  'Hanukkah Dreidel',
  'Star of David',
  'Kwanzaa Unity Cup',
  'Polish Hand-Blown "Bombka" Teardrop',
  'Pierogi',
];

var BUFFER_REEL_2_ = [
  'Matte Rustic Red',
  'Matte Rustic Gold',
  'Matte Rustic Green',
  'Matte Pearlescent White',
  'Candy Cane Stripes',
  'Emerald Glitter',
  'Midnight Starry Sky',
  'Hanukkah Blue & Silver',
  'Kwanzaa Red-Black-Green Woven Stripes',
  'Polish Łowicz Folk-Art Florals (Wycinanki)',
];

var BUFFER_REEL_3_ = [
  'Santa Cat',
  'Laptop with Stickers',
  'Espresso Cup',
  'Party Parrot',
  'Glowing Menorah',
  'Plate of Latkes',
  'Kwanzaa Seven Candles (Mishumaa Saba)',
  'Kraków Foil Castle (Szopka)',
  'Scarf-Wearing Pierogi',
];

var BUFFER_REEL_4_ = [
  'Velvet Bow',
  'Reindeer Antlers',
  'Mini Santa Hat',
  'Holly Sprig',
  'Glowing Fairy Lights',
  'Blue & Silver Ribbon',
  'Red-Black-Green Ribbon',
  'Polish Folk Ribbon Crown',
];

var BUFFER_REEL_5_ = [
  'Gentle Snowfall',
  'Golden Sparkles',
  'Festive Confetti',
  'Warm Candlelight Glow',
  'Floating Coffee Beans',
];

var BUFFER_TISSUES_ = [
  'crimson_holly',
  'snowy_silver',
  'gold_starburst',
  'emerald_pine',
  'hanukkah_blue',
  'kwanzaa_woven',
];

var BUFFER_PAPERS_ = [
  'candy_cane',
  'holly_pine',
  'hanukkah_silver',
  'tartan_plaid',
  'gold_snowflakes',
  'lowicz_floral',
];

var BUFFER_RIBBONS_ = [
  'velvet_crimson',
  'shimmer_gold',
  'frosty_blue',
  'holiday_tartan',
  'folk_floral',
];

var BUFFER_BOWS_ = ['perfect', 'double', 'classic'];

var BUFFER_TAGS_ = ['seal_gold', 'seal_kraft', 'seal_blue', 'seal_holly'];

var BUFFER_SENDERS_ = [
  'Kris Kringle',
  'Mrs. Claus',
  'Barnaby B.',
  'Clara Frost',
  'Ginger Snap',
  'Peppermint Pete',
  'Holly Berry',
  'Tinsel & Twine',
  'Cocoa Express',
  'Nutmeg Ned',
  'Marzipan Mae',
  'Snowglobe Sam',
  'Chestnut Charlie',
  'Cranberry Chris',
  'Pinecone Pat',
  'Cinnamon Sue',
  'Starlight Stella',
  'Sugarplum Lou',
  'Mistletoe Max',
  'Caroler Claire',
  'Lantern Leo',
  'Winterberry',
  'Jingle Jack',
  'Frosted Fiona',
  'Poinsettia Pam',
  'Sparkle Stu',
  'Velvet Vera',
  'Bells & Bows',
];

function mul32_(a, b) {
  var ah = (a >>> 16) & 0xffff;
  var al = a & 0xffff;
  var bh = (b >>> 16) & 0xffff;
  var bl = b & 0xffff;
  return (al * bl + (((ah * bl + al * bh) << 16) >>> 0)) >>> 0;
}

function hashString_(input) {
  var h = 2166136261;
  for (var i = 0; i < input.length; i++) {
    h ^= input.charCodeAt(i);
    h = mul32_(h, 16777619);
  }
  return h >>> 0;
}

function makeRng_(seedStr) {
  var state = hashString_(seedStr) || 1;
  function step() {
    state = (state + 0x6d2b79f5) >>> 0;
    var t = mul32_(state ^ (state >>> 15), state | 1);
    t = (t ^ (t + mul32_(t ^ (t >>> 7), t | 61))) >>> 0;
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  }
  step();
  step();
  step();
  return step;
}

function pickFrom_(arr, rng) {
  var idx = Math.floor(rng() * arr.length) % arr.length;
  return arr[idx];
}

function pickDailySender_(dateKey, salt, slotIndex) {
  var pool = BUFFER_SENDERS_.slice();
  var shuffleRng = makeRng_('daily-senders:' + dateKey + ':' + salt);
  for (var i = pool.length - 1; i > 0; i--) {
    var j = Math.floor(shuffleRng() * (i + 1));
    var tmp = pool[i];
    pool[i] = pool[j];
    pool[j] = tmp;
  }
  return pool[slotIndex % pool.length];
}

function getTodayDateKey_() {
  return Utilities.formatDate(new Date(), 'UTC', 'yyyy-MM-dd');
}

function generateBufferGiftById_(giftId) {
  var dateMatch = giftId.match(/^buffer_(\d{4}-\d{2}-\d{2})_(?:([a-z0-9]+)_)?(\d+)$/i);
  var dateKey = dateMatch ? dateMatch[1] : '2026-11-01';
  var salt = dateMatch && dateMatch[2] ? dateMatch[2] : '';
  var slotIndex = dateMatch ? Number(dateMatch[3]) : hashString_(giftId);

  var rng = makeRng_('workshop-gift:v2:' + giftId);
  var sender = dateMatch
    ? pickDailySender_(dateKey, salt, slotIndex)
    : pickFrom_(BUFFER_SENDERS_, rng);

  var shape = pickFrom_(BUFFER_REEL_1_, rng);
  var pattern = pickFrom_(BUFFER_REEL_2_, rng);
  var sticker = pickFrom_(BUFFER_REEL_3_, rng);
  var topper = pickFrom_(BUFFER_REEL_4_, rng);
  var effect = pickFrom_(BUFFER_REEL_5_, rng);
  var tissue = pickFrom_(BUFFER_TISSUES_, rng);
  var paper = pickFrom_(BUFFER_PAPERS_, rng);
  var ribbon = pickFrom_(BUFFER_RIBBONS_, rng);
  var bow = pickFrom_(BUFFER_BOWS_, rng);
  var tag = pickFrom_(BUFFER_TAGS_, rng);

  var createdAt = dateKey + 'T09:00:00.000Z';

  return {
    gift_id: giftId,
    creator_email: 'gift+' + (hashString_(sender) % 1000) + '@northpole.workshop',
    creator_name: sender,
    reel1_shape: shape,
    reel2_pattern: pattern,
    reel3_sticker: sticker,
    reel4_topper: topper,
    reel5_effect: effect,
    wrap_style:
      'tissue:' + tissue + '|paper:' + paper + '|ribbon:' + ribbon + '|bow:' + bow + '|tag:' + tag,
    created_at: createdAt,
    is_buffer: true,
  };
}

function resolveGiftsForUser_(allOrnaments, userEmail, unwrappedIds, sessionSalt) {
  var me = normalizeEmail_(userEmail);
  var cleanSalt = String(sessionSalt || '').replace(/[^a-z0-9]/gi, '').toLowerCase();
  var unwrappedMap = {};
  for (var i = 0; i < unwrappedIds.length; i++) {
    unwrappedMap[unwrappedIds[i]] = true;
  }

  var selfCraftedCount = 0;
  var teammateOrnaments = [];
  var unopenedTeammateCount = 0;

  for (var j = 0; j < allOrnaments.length; j++) {
    var orn = allOrnaments[j];
    if (me && normalizeEmail_(orn.creator_email) === me) {
      selfCraftedCount += 1;
    } else {
      teammateOrnaments.push(orn);
      if (!unwrappedMap[orn.gift_id]) {
        unopenedTeammateCount += 1;
      }
    }
  }

  var dateKey = getTodayDateKey_();
  var unwrappedTodayBufferCount = 0;
  for (var u = 0; u < unwrappedIds.length; u++) {
    if (unwrappedIds[u].indexOf('buffer_' + dateKey + '_') === 0) {
      unwrappedTodayBufferCount += 1;
    }
  }

  var dailyQuota = 2 + (hashString_('daily-quota:' + dateKey + ':' + me + ':' + cleanSalt) % 5);
  var remainingBufferNeeded = Math.max(0, dailyQuota - unopenedTeammateCount - unwrappedTodayBufferCount);

  var selectedMap = {};
  var bufferOrnaments = [];

  for (var k = 0; k < unwrappedIds.length; k++) {
    var existingId = unwrappedIds[k];
    if (existingId.indexOf('buffer_') === 0 && !selectedMap[existingId]) {
      selectedMap[existingId] = true;
      bufferOrnaments.push(generateBufferGiftById_(existingId));
    }
  }

  var addedNew = 0;
  var maxScan = remainingBufferNeeded + unwrappedIds.length + 12;
  for (var n = 0; n < maxScan && addedNew < remainingBufferNeeded; n++) {
    var todayId = cleanSalt
      ? 'buffer_' + dateKey + '_' + cleanSalt + '_' + n
      : 'buffer_' + dateKey + '_' + n;
    if (!selectedMap[todayId]) {
      selectedMap[todayId] = true;
      bufferOrnaments.push(generateBufferGiftById_(todayId));
      addedNew += 1;
    }
  }

  return {
    ornaments: teammateOrnaments.concat(bufferOrnaments),
    selfCraftedCount: selfCraftedCount,
  };
}

function handleBootstrap_(requestedEmailInput, sessionSalt) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ornamentsSheet = ensureTab_(ss, TAB_ORNAMENTS, ORNAMENT_HEADERS);
  var progressSheet = ensureTab_(ss, TAB_USER_PROGRESS, PROGRESS_HEADERS);

  var sessionEmail = getActiveGoogleEmail_();
  var requestedEmail = normalizeEmail_(sessionEmail || requestedEmailInput);

  var ornaments = readTable_(ornamentsSheet, ORNAMENT_HEADERS);
  var users = readTable_(progressSheet, PROGRESS_HEADERS);

  var currentUser = null;
  if (requestedEmail) {
    var match = users.filter(function (u) {
      return normalizeEmail_(u.user_email) === requestedEmail;
    })[0];
    if (!match) {
      var displayName = requestedEmail.split('@')[0];
      progressSheet.appendRow([requestedEmail, displayName, '', '{}']);
      currentUser = {
        user_email: requestedEmail,
        user_name: displayName,
        unwrapped_ids: [],
        tree_layout: {},
      };
    } else {
      currentUser = {
        user_email: normalizeEmail_(match.user_email),
        user_name: match.user_name || requestedEmail,
        unwrapped_ids: parseUnwrappedIds_(match.unwrapped_ids),
        tree_layout: parseTreeLayout_(match.tree_layout_json),
      };
    }
  }

  var resolved = resolveGiftsForUser_(
    ornaments,
    requestedEmail,
    currentUser ? currentUser.unwrapped_ids : [],
    sessionSalt || Utilities.getUuid().slice(0, 6)
  );

  return {
    ok: true,
    mode: 'google_sheets',
    detectedEmail: sessionEmail || null,
    ornaments: resolved.ornaments,
    selfCraftedCount: resolved.selfCraftedCount,
    userProgress: currentUser,
  };
}

function handleCreateOrnament_(body) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ornamentsSheet = ensureTab_(ss, TAB_ORNAMENTS, ORNAMENT_HEADERS);
  ensureTab_(ss, TAB_USER_PROGRESS, PROGRESS_HEADERS);

  var sessionEmail = getActiveGoogleEmail_();
  var giftId =
    String(body.gift_id || '').trim() ||
    'gift_' + new Date().getTime() + '_' + Math.floor(Math.random() * 10000);
  var createdAt = String(body.created_at || '') || new Date().toISOString();
  var creatorEmail = normalizeEmail_(sessionEmail || body.creator_email);
  var creatorName = String(body.creator_name || '').trim() || creatorEmail;

  ornamentsSheet.appendRow([
    giftId,
    creatorEmail,
    creatorName,
    String(body.reel1_shape || ''),
    String(body.reel2_pattern || ''),
    String(body.reel3_sticker || ''),
    String(body.reel4_topper || ''),
    String(body.reel5_effect || ''),
    String(body.wrap_style || ''),
    createdAt,
  ]);

  return {
    ok: true,
    ornament: {
      gift_id: giftId,
      creator_email: creatorEmail,
      creator_name: creatorName,
      reel1_shape: String(body.reel1_shape || ''),
      reel2_pattern: String(body.reel2_pattern || ''),
      reel3_sticker: String(body.reel3_sticker || ''),
      reel4_topper: String(body.reel4_topper || ''),
      reel5_effect: String(body.reel5_effect || ''),
      wrap_style: String(body.wrap_style || ''),
      created_at: createdAt,
    },
  };
}

function handleUnwrapOrnament_(body) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureTab_(ss, TAB_ORNAMENTS, ORNAMENT_HEADERS);
  var progressSheet = ensureTab_(ss, TAB_USER_PROGRESS, PROGRESS_HEADERS);

  var sessionEmail = getActiveGoogleEmail_();
  var uEmail = normalizeEmail_(sessionEmail || body.user_email);
  var gId = String(body.gift_id || '').trim();
  var coord = body.coord || null;
  if (!uEmail || !gId) {
    return { ok: false, error: 'Missing user_email or gift_id' };
  }

  var idx = findUserRowIndexByEmail_(progressSheet, uEmail);
  var unwrapped = [];
  var layout = {};
  var uName = uEmail.split('@')[0];

  if (idx === -1) {
    unwrapped = [gId];
    if (coord) layout[gId] = coord;
    progressSheet.appendRow([uEmail, uName, unwrapped.join(','), JSON.stringify(layout)]);
  } else {
    var row = progressSheet.getRange(idx, 1, 1, PROGRESS_HEADERS.length).getValues()[0];
    uName = String(row[1] || uName);
    unwrapped = parseUnwrappedIds_(row[2]);
    if (unwrapped.indexOf(gId) === -1) {
      unwrapped.push(gId);
    }
    layout = parseTreeLayout_(row[3]);
    if (coord) {
      layout[gId] = coord;
    }
    progressSheet.getRange(idx, 3).setValue(unwrapped.join(','));
    progressSheet.getRange(idx, 4).setValue(JSON.stringify(layout));
  }

  return {
    ok: true,
    userProgress: {
      user_email: uEmail,
      user_name: uName,
      unwrapped_ids: unwrapped,
      tree_layout: layout,
    },
  };
}

function handleSaveTreeLayout_(body) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureTab_(ss, TAB_ORNAMENTS, ORNAMENT_HEADERS);
  var progressSheet = ensureTab_(ss, TAB_USER_PROGRESS, PROGRESS_HEADERS);

  var sessionEmail = getActiveGoogleEmail_();
  var tEmail = normalizeEmail_(sessionEmail || body.user_email);
  var nextLayout = body.tree_layout || {};
  if (!tEmail) {
    return { ok: false, error: 'Missing user_email' };
  }
  var rIdx = findUserRowIndexByEmail_(progressSheet, tEmail);
  var existingUnwrapped = [];
  var rName = tEmail.split('@')[0];
  if (rIdx === -1) {
    progressSheet.appendRow([tEmail, rName, '', JSON.stringify(nextLayout)]);
  } else {
    var rVals = progressSheet.getRange(rIdx, 1, 1, PROGRESS_HEADERS.length).getValues()[0];
    rName = String(rVals[1] || rName);
    existingUnwrapped = parseUnwrappedIds_(rVals[2]);
    progressSheet.getRange(rIdx, 4).setValue(JSON.stringify(nextLayout));
  }

  return {
    ok: true,
    userProgress: {
      user_email: tEmail,
      user_name: rName,
      unwrapped_ids: existingUnwrapped,
      tree_layout: nextLayout,
    },
  };
}

function readSortedLeaderboard_(ss) {
  var sheet = ss.getSheetByName(TAB_SECRET_ARCADE);
  if (!sheet) return [];
  var rows = readTable_(sheet, ARCADE_HEADERS);
  return rows
    .map(function (r) {
      return {
        entry_id: String(r.entry_id || ''),
        player_email: String(r.player_email || ''),
        player_name: String(r.player_name || 'Elf Pilot'),
        score: Number(r.score || 0),
        delivered: Number(r.delivered || 0),
        total_lit: Number(r.total_lit || 10),
        bullseyes: Number(r.bullseyes || 0),
        inflatables_popped: Number(r.inflatables_popped || 0),
        created_at: String(r.created_at || ''),
      };
    })
    .sort(function (a, b) {
      if (b.score !== a.score) return b.score - a.score;
      if (b.delivered !== a.delivered) return b.delivered - a.delivered;
      return String(b.created_at).localeCompare(String(a.created_at));
    })
    .slice(0, 15);
}

function handleGetSecretLeaderboard_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  return {
    ok: true,
    entries: readSortedLeaderboard_(ss),
  };
}

function handleSubmitSecretScore_(body) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ensureTab_(ss, TAB_SECRET_ARCADE, ARCADE_HEADERS);

  var sessionEmail = getActiveGoogleEmail_();
  var pEmail = normalizeEmail_(sessionEmail || body.player_email) || 'anon@northpole.workshop';
  var pName = String(body.player_name || '').trim().slice(0, 24) || pEmail.split('@')[0];
  var entryId = 'arc_' + new Date().getTime() + '_' + Math.floor(Math.random() * 10000);
  var createdAt = new Date().toISOString();

  sheet.appendRow([
    entryId,
    pEmail,
    pName,
    Math.max(0, Math.round(Number(body.score || 0))),
    Math.max(0, Math.round(Number(body.delivered || 0))),
    Math.max(1, Math.round(Number(body.total_lit || 10))),
    Math.max(0, Math.round(Number(body.bullseyes || 0))),
    Math.max(0, Math.round(Number(body.inflatables_popped || 0))),
    createdAt,
  ]);

  return {
    ok: true,
    entries: readSortedLeaderboard_(ss),
  };
}

function isSeasonLocked_() {
  var tz = 'UTC';
  try {
    tz = Session.getScriptTimeZone() || 'UTC';
  } catch (e) {
    tz = 'UTC';
  }
  var today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  return today >= LOCK_DATE_KEY_;
}

function lockedResponse_() {
  return {
    ok: false,
    locked: true,
    error: 'The holiday ornament season closed on January 1, 2028.',
  };
}

// --- Direct google.script.run endpoints for standalone HtmlService Web App ---
function gasBootstrap(userEmail, sessionSalt) {
  try {
    if (isSeasonLocked_()) return lockedResponse_();
    return handleBootstrap_(userEmail, sessionSalt);
  } catch (err) {
    return { ok: false, error: String(err) };
  }
}

function gasCreateOrnament(body) {
  if (isSeasonLocked_()) return lockedResponse_();
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    return handleCreateOrnament_(body || {});
  } catch (err) {
    return { ok: false, error: String(err) };
  } finally {
    lock.releaseLock();
  }
}

function gasUnwrapOrnament(body) {
  if (isSeasonLocked_()) return lockedResponse_();
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    return handleUnwrapOrnament_(body || {});
  } catch (err) {
    return { ok: false, error: String(err) };
  } finally {
    lock.releaseLock();
  }
}

function gasSaveTreeLayout(body) {
  if (isSeasonLocked_()) return lockedResponse_();
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    return handleSaveTreeLayout_(body || {});
  } catch (err) {
    return { ok: false, error: String(err) };
  } finally {
    lock.releaseLock();
  }
}

function gasGetSecretLeaderboard() {
  try {
    if (isSeasonLocked_()) return lockedResponse_();
    return handleGetSecretLeaderboard_();
  } catch (err) {
    return { ok: false, error: String(err) };
  }
}

function gasSubmitSecretScore(body) {
  if (isSeasonLocked_()) return lockedResponse_();
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    return handleSubmitSecretScore_(body || {});
  } catch (err) {
    return { ok: false, error: String(err) };
  } finally {
    lock.releaseLock();
  }
}

// --- HTTP Web App Entry Points (serves standalone HtmlService UI OR JSON API) ---
function doGet(e) {
  try {
    var params = (e && e.parameter) || {};
    var action = params.action || '';

    if (!action) {
      if (isSeasonLocked_()) {
        try {
          return HtmlService.createHtmlOutputFromFile('construction')
            .setTitle("Season Finale · Ornament Gift Gizmo")
            .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
            .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
        } catch (missingConstructionErr) {
          // Fallback to Index if construction.html was not added yet (Index also enforces lock date)
        }
      }
      return HtmlService.createHtmlOutputFromFile('Index')
        .setTitle("Secret Santa's Ornament Gift Gizmo")
        .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
    }

    if (isSeasonLocked_()) {
      return jsonResponse_(lockedResponse_());
    }

    if (action === 'ornaments') {
      var ss = SpreadsheetApp.getActiveSpreadsheet();
      var ornamentsSheet = ensureTab_(ss, TAB_ORNAMENTS, ORNAMENT_HEADERS);
      return jsonResponse_({
        ok: true,
        ornaments: readTable_(ornamentsSheet, ORNAMENT_HEADERS),
      });
    }

    if (action === 'secretLeaderboard') {
      return jsonResponse_(handleGetSecretLeaderboard_());
    }

    return jsonResponse_(handleBootstrap_(params.user_email, params.salt));
  } catch (err) {
    return jsonResponse_({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  if (isSeasonLocked_()) {
    return jsonResponse_(lockedResponse_());
  }
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    var action = body.action || '';

    if (action === 'createOrnament') {
      return jsonResponse_(handleCreateOrnament_(body));
    }
    if (action === 'unwrapOrnament') {
      return jsonResponse_(handleUnwrapOrnament_(body));
    }
    if (action === 'saveTreeLayout') {
      return jsonResponse_(handleSaveTreeLayout_(body));
    }
    if (action === 'submitSecretScore') {
      return jsonResponse_(handleSubmitSecretScore_(body));
    }

    return jsonResponse_({ ok: false, error: 'Unknown action: ' + action });
  } catch (err) {
    return jsonResponse_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

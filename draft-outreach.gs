/**
 * Ignite The Label — Outreach Draft Generator (Google Apps Script)
 * =================================================================
 * Reads contacts from a Google Sheet and creates one ready-to-send
 * Gmail DRAFT per artist. It NEVER sends anything automatically.
 *
 * WHY THIS EXISTS
 *   Instead of regenerating a hardcoded script for every batch, this
 *   reads your sheet directly. Update the sheet, click Run, done.
 *
 * WHAT IT DOES PER ROW
 *   - Subject line = the artist name
 *   - Picks the LICENSING or BUYOUT template from your status column
 *     (defaults to LICENSING if the status is blank/unclear — the
 *      safer, lower-commitment ask)
 *   - Reads ALL email columns and consolidates multiple addresses
 *     into ONE draft with multiple recipients
 *   - Cleans emails: strips "mailto:", trailing slashes, internal
 *     spaces, lowercases, validates, and de-dupes
 *   - Skips rows with no valid email and reports them at the end
 *   - Styling: Google Sans, 11pt, line-height 1.15
 *
 * =================================================================
 * HOW TO USE
 *   OPTION A — bound to the sheet (recommended):
 *     1. Open your Google Sheet as the scouts@ account.
 *     2. Extensions > Apps Script.
 *     3. Paste this whole file, Save.
 *     4. Leave CONFIG.SPREADSHEET_ID = '' (it uses the open sheet).
 *
 *   OPTION B — standalone project (script.google.com):
 *     1. New Project, paste this file, Save.
 *     2. Open your sheet in the browser and copy the ID from the URL:
 *        docs.google.com/spreadsheets/d/THIS_LONG_ID/edit
 *     3. Paste it into CONFIG.SPREADSHEET_ID below.
 *
 *   THEN (either option):
 *     5. Set CONFIG.SHEET_NAME to the tab you want, or '' for the
 *        active/first tab.
 *     6. Run  previewDrafts  first — it logs what WOULD happen and
 *        creates NOTHING. Read View > Logs.
 *     7. If the log looks right, run  createAllDrafts  and approve the
 *        Gmail permission prompt.
 *     8. Open Gmail > Drafts. Review, then send (spaced out).
 * =================================================================
 */

// ----------------------------- CONFIG -----------------------------
var CONFIG = {
  // OPTION B only: paste the spreadsheet ID OR the full Sheets URL.
  // (A full URL is fine — the script extracts the ID, and if SHEET_NAME
  // is blank it will also use the URL's gid to pick that exact tab.)
  // Leave '' when bound to the sheet (Extensions > Apps Script).
  SPREADSHEET_ID: '',

  // '' = active/first tab. Or a specific tab name, e.g. '0529'.
  SHEET_NAME: '',

  // Columns are matched by keyword against your header row
  // (case-insensitive, partial match), in the order listed here.
  // The first keyword that matches any column wins.
  ARTIST_HEADERS: ['artist', 'name', 'act', 'project'],
  STATUS_HEADERS: ['type', 'status', 'pipeline', 'deal'],
  EMAIL_HEADERS:  ['email', 'e-mail', 'mail', 'contact'],

  // A row is BUYOUT if its status cell contains any of these words.
  // Everything else (including blank) => LICENSING.
  BUYOUT_KEYWORDS: ['buyout', 'buy out', 'acquisition', 'acquire', 'purchase'],

  // Signature
  SENDER_NAME: 'Gavin Roy',
  COMPANY: 'Ignite The Label',
  WEBSITE: 'ignitethelabel.com',

  // Pause to avoid Gmail rate limits
  THROTTLE_EVERY: 10,
  THROTTLE_MS: 1500
};
// --------------------------------------------------------------------


/** Public entry point: creates the drafts. */
function createAllDrafts() {
  run_(false);
}

/** Public entry point: dry run. Logs what WOULD happen, creates nothing. */
function previewDrafts() {
  run_(true);
}


// =========================== INTERNALS ==============================

function run_(previewOnly) {
  var sheet = getSheet_();
  var values = sheet.getDataRange().getValues();
  if (values.length < 2) {
    Logger.log('No data rows found in sheet "%s".', sheet.getName());
    return;
  }

  var header = values[0];
  var artistCol = findColumn_(header, CONFIG.ARTIST_HEADERS);
  var statusCol = findColumn_(header, CONFIG.STATUS_HEADERS);
  var emailCols = findColumns_(header, CONFIG.EMAIL_HEADERS);

  if (artistCol < 0) {
    throw new Error('Could not find an artist/name column. Headers seen: ' + header.join(' | '));
  }
  if (emailCols.length === 0) {
    throw new Error('Could not find an email column. Headers seen: ' + header.join(' | '));
  }

  var created = 0;
  var skipped = [];   // artist names
  var multi = [];     // {artist, count}
  var cleaned = [];   // {artist, before, after}
  var rows = values.slice(1);

  for (var i = 0; i < rows.length; i++) {
    var row = rows[i];
    var artist = String(row[artistCol] || '').trim();
    if (!artist) continue; // blank row

    // Gather raw email text from every email column on this row.
    var rawParts = [];
    for (var e = 0; e < emailCols.length; e++) {
      var cell = String(row[emailCols[e]] || '').trim();
      if (cell) rawParts.push(cell);
    }
    var rawEmail = rawParts.join(', ');
    var parsed = parseEmails_(rawEmail);

    if (parsed.emails.length === 0) {
      skipped.push(artist);
      continue;
    }
    if (parsed.changed) {
      cleaned.push({ artist: artist, before: rawEmail, after: parsed.emails.join(', ') });
    }
    if (parsed.emails.length > 1) {
      multi.push({ artist: artist, count: parsed.emails.length });
    }

    var statusVal = statusCol >= 0 ? String(row[statusCol] || '') : '';
    var isBuyout = matchesAny_(statusVal, CONFIG.BUYOUT_KEYWORDS);
    var to = parsed.emails.join(',');

    if (previewOnly) {
      Logger.log('[%s] %s -> %s', isBuyout ? 'BUYOUT ' : 'LICENSE', artist, to);
    } else {
      GmailApp.createDraft(to, artist, plainText_(artist, isBuyout), {
        htmlBody: buildBody_(artist, isBuyout)
      });
      created++;
      if (created % CONFIG.THROTTLE_EVERY === 0) {
        Utilities.sleep(CONFIG.THROTTLE_MS);
      }
    }
  }

  // ---------------------------- REPORT ----------------------------
  Logger.log('==================================================');
  Logger.log(previewOnly ? 'PREVIEW — no drafts created' : 'DONE — drafts created: ' + created);
  Logger.log('Sheet: %s', sheet.getName());

  if (multi.length) {
    Logger.log('--- Multiple recipients consolidated (%s) ---', multi.length);
    multi.forEach(function (m) { Logger.log('  %s: %s recipients', m.artist, m.count); });
  }
  if (cleaned.length) {
    Logger.log('--- Emails cleaned (%s) ---', cleaned.length);
    cleaned.forEach(function (c) { Logger.log('  %s: "%s" -> "%s"', c.artist, c.before, c.after); });
  }
  if (skipped.length) {
    Logger.log('--- Skipped, no valid email (%s) ---', skipped.length);
    skipped.forEach(function (a) { Logger.log('  %s', a); });
  }
  Logger.log('==================================================');
}


/** Resolves the target sheet whether bound or standalone. */
function getSheet_() {
  var raw = String(CONFIG.SPREADSHEET_ID || '').trim();
  var ss;

  if (raw) {
    ss = SpreadsheetApp.openById(extractId_(raw));
  } else {
    ss = SpreadsheetApp.getActive();
  }
  if (!ss) {
    throw new Error('No spreadsheet available. If you are running from ' +
      'script.google.com, set CONFIG.SPREADSHEET_ID to your sheet ID or URL.');
  }

  // 1) Explicit tab name wins.
  if (CONFIG.SHEET_NAME) {
    var named = ss.getSheetByName(CONFIG.SHEET_NAME);
    if (!named) {
      throw new Error('Tab "' + CONFIG.SHEET_NAME + '" not found. Tabs available: ' + listTabs_(ss));
    }
    return named;
  }

  // 2) No tab name: if the pasted URL had a gid, use that exact tab.
  var gid = extractGid_(raw);
  if (gid !== null) {
    var sheets = ss.getSheets();
    for (var i = 0; i < sheets.length; i++) {
      if (sheets[i].getSheetId() === gid) return sheets[i];
    }
  }

  // 3) Fall back to the active/first tab.
  return ss.getActiveSheet() || ss.getSheets()[0];
}


/** Accepts a raw ID, a full Sheets URL, or "ID/edit?gid=..." and returns the ID. */
function extractId_(s) {
  var byPath = String(s).match(/\/d\/([a-zA-Z0-9_-]+)/);   // .../d/<id>/edit
  if (byPath) return byPath[1];
  var leading = String(s).match(/^([a-zA-Z0-9_-]{20,})/);  // "<id>/edit?gid=..."
  if (leading) return leading[1];
  return String(s).trim();
}


/** Pulls a gid (tab id) out of a pasted URL, or null if none. */
function extractGid_(s) {
  var m = String(s).match(/[#&?]gid=(\d+)/);
  return m ? parseInt(m[1], 10) : null;
}


/** Comma-separated list of tab names, for error messages. */
function listTabs_(ss) {
  return ss.getSheets().map(function (sh) { return '"' + sh.getName() + '"'; }).join(', ');
}


/**
 * Returns the index of the first column matching a keyword, checking
 * keywords in PRIORITY ORDER (so strong aliases win over weak ones).
 */
function findColumn_(header, keywords) {
  for (var k = 0; k < keywords.length; k++) {
    var kw = keywords[k].toLowerCase();
    for (var c = 0; c < header.length; c++) {
      var h = String(header[c] || '').toLowerCase().trim();
      if (h && h.indexOf(kw) !== -1) return c;
    }
  }
  return -1;
}


/** Returns ALL column indices whose header matches any keyword. */
function findColumns_(header, keywords) {
  var found = [];
  for (var c = 0; c < header.length; c++) {
    var h = String(header[c] || '').toLowerCase().trim();
    if (!h) continue;
    for (var k = 0; k < keywords.length; k++) {
      if (h.indexOf(keywords[k].toLowerCase()) !== -1) {
        found.push(c);
        break;
      }
    }
  }
  return found;
}


function matchesAny_(text, keywords) {
  var t = String(text || '').toLowerCase();
  for (var i = 0; i < keywords.length; i++) {
    if (t.indexOf(keywords[i].toLowerCase()) !== -1) return true;
  }
  return false;
}


/**
 * Splits a raw cell (or merged cells) into clean, valid, de-duped
 * email addresses. Correctly handles BOTH:
 *   - one email with stray spaces:  "v a i r o @ v a i r o m u s i c . c o m"
 *   - several emails in one cell:   "a@x.com, b@y.com" or "a@x.com b@y.com"
 * Also strips "mailto:" and trailing slashes, and lowercases.
 * Returns { emails: [...], changed: bool }.
 */
function parseEmails_(raw) {
  // Normalize newlines to commas first, then split only on commas and
  // semicolons (NOT spaces) so a single spaced-out email survives.
  var text = String(raw || '').replace(/[\r\n]+/g, ',');
  var chunks = text.split(/[,;]+/);
  var out = [];
  var seen = {};
  var changed = false;

  function push_(addr, sourceToken) {
    if (!isValidEmail_(addr)) return false;
    if (addr !== sourceToken) changed = true; // cleaning/casing happened
    if (seen[addr]) { changed = true; return true; } // duplicate dropped
    seen[addr] = true;
    out.push(addr);
    return true;
  }

  for (var i = 0; i < chunks.length; i++) {
    var chunk = chunks[i].trim();
    if (!chunk) continue;

    // Attempt 1: treat the whole chunk as ONE email and collapse spaces.
    var collapsed = normalize_(chunk).replace(/\s+/g, '');
    if (isValidEmail_(collapsed)) {
      push_(collapsed, chunk);
      continue;
    }

    // Attempt 2: the chunk is probably several space-separated emails.
    var tokens = chunk.split(/\s+/);
    var any = false;
    for (var t = 0; t < tokens.length; t++) {
      var norm = normalize_(tokens[t]);
      if (push_(norm, tokens[t])) any = true;
      else if (tokens[t]) changed = true; // a token was dropped
    }
    if (!any) changed = true; // nothing usable in this chunk
  }

  return { emails: out, changed: changed };
}


/** Strips mailto:, trailing slashes/backslashes, and lowercases. */
function normalize_(s) {
  return String(s)
    .replace(/^mailto:/i, '')
    .replace(/[\\/]+$/, '')
    .toLowerCase()
    .trim();
}


function isValidEmail_(e) {
  return /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(e);
}


/** Builds the styled HTML body. */
function buildBody_(artist, isBuyout) {
  var fontStack = "'Google Sans', Roboto, Arial, sans-serif";
  var p = 'margin:0 0 11px 0; font-family:' + fontStack + '; font-size:11pt;';
  var line = 'font-family:' + fontStack + '; font-size:11pt;';
  var a = esc_(artist);

  var openingLine, workLine, askLine;
  if (isBuyout) {
    openingLine = "I came across " + a + "'s catalog and wanted to reach out directly.";
    workLine = "We work with artists and their teams on catalog acquisitions, and based on what's there, I think there's a conversation worth having.";
    askLine = "Would you be open to connecting for a quick call?";
  } else {
    openingLine = "I've been going through " + a + "'s catalog and wanted to reach out.";
    workLine = "We work with artists and their teams on catalog licensing deals, and I think the music could be a strong fit for something we're currently developing.";
    askLine = "Would you be open to a quick call to explore it?";
  }

  return '' +
    '<div style="line-height:1.15; ' + line + '">' +
      '<p style="' + p + '">Hey ' + a + ',</p>' +
      '<p style="' + p + '">' + openingLine + ' ' + workLine + '</p>' +
      '<p style="' + p + '">' + askLine + '</p>' +
      '<p style="' + p + '">Best,</p>' +
      '<div style="' + line + '">' +
        '<b style="' + line + '">' + CONFIG.SENDER_NAME + '</b><br>' +
        '<i style="' + line + '">' + CONFIG.COMPANY + '</i><br>' +
        '<a href="https://' + CONFIG.WEBSITE + '" style="' + line + '">' + CONFIG.WEBSITE + '</a>' +
      '</div>' +
    '</div>';
}


/** Plain-text fallback. */
function plainText_(artist, isBuyout) {
  var openingLine, workLine, askLine;
  if (isBuyout) {
    openingLine = "I came across " + artist + "'s catalog and wanted to reach out directly.";
    workLine = "We work with artists and their teams on catalog acquisitions, and based on what's there, I think there's a conversation worth having.";
    askLine = "Would you be open to connecting for a quick call?";
  } else {
    openingLine = "I've been going through " + artist + "'s catalog and wanted to reach out.";
    workLine = "We work with artists and their teams on catalog licensing deals, and I think the music could be a strong fit for something we're currently developing.";
    askLine = "Would you be open to a quick call to explore it?";
  }
  return 'Hey ' + artist + ',\n\n' +
    openingLine + ' ' + workLine + '\n\n' +
    askLine + '\n\n' +
    'Best,\n' +
    CONFIG.SENDER_NAME + '\n' +
    CONFIG.COMPANY + '\n' +
    CONFIG.WEBSITE;
}


function esc_(s) {
  return String(s)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

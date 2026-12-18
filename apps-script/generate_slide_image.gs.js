/**
 * ============================================================================
 * ON-DEMAND STATUS SLIDE IMAGE — Apps Script backend
 * ============================================================================
 * Paste this whole file's contents into a NEW script file in the live Apps
 * Script project (Code.gs sidebar -> + -> Script -> name it e.g.
 * "SlideImage.gs"). Functions in different files in the same Apps Script
 * project share scope automatically, so nothing else needs to move.
 *
 * ONE-TIME SETUP before this works:
 *
 * 1. Scopes: open appsscript.json (Project Settings -> "Show appsscript.json
 *    manifest file" checkbox) and make sure oauthScopes includes:
 *      "https://www.googleapis.com/auth/presentations"
 *      "https://www.googleapis.com/auth/drive"
 *    (spreadsheets scope is presumably already there for the rest of the app).
 *    After adding these, redeploy and re-authorize when Google prompts you.
 *
 * 2. Advanced Service: in the Apps Script editor, Services (+) -> add
 *    "Slides API" (this enables Slides.Presentations... if you ever want it;
 *    NOT required for the code below, which calls the REST endpoint directly
 *    via UrlFetchApp + the script's own OAuth token — simpler, no extra
 *    service needed. Skip this step unless you want it for something else.)
 *
 * 3. Wire it into your existing doPost(e) action dispatch. Find the
 *    if/else-if chain that handles payload.action ("list", "create",
 *    "update", "delete", ...) and add one branch:
 *
 *      } else if (action === 'generateSlideImage') {
 *        result = handleGenerateSlideImage_(payload);
 *
 *    That's the only change needed to your existing doPost.
 * ============================================================================
 */

// ---- CONFIG ----------------------------------------------------------------
var SLIDE_TEMPLATE_PRESENTATION_ID = '1K40p1joDl-gP4Re3dA1avXouQJbjKHnPDpkaXCh0pDI';
// SPREADSHEET_ID: reuse the constant your existing script already defines
// (e.g. SHEET_ID). If your script's spreadsheet-id constant has a different
// name, change the one reference below in handleGenerateSlideImage_().
var SLIDE_IMAGE_SPREADSHEET_ID = '191tPXPnqbZzw-CkPeEttvdj17Jltnv38PKmFFMkg2NU';

var MILESTONES_ROW_CAP = 7;
var RAID_ROW_CAP = 5;

var MILESTONE_STATUS_COLOR = {
  'complete': '63BF70', 'completed': '63BF70',
  'delayed': 'C9272D', 'behind schedule': 'C9272D',
  'not started': '90969B',
  'in progress': '2E86C1',
  'on track': '2E86C1',
  'planned': '8A8F98',
  'on hold': '7A1F23'
};

var RAID_STATUS_FILL = {
  'complete': 'C6E6B3', 'completed': 'C6E6B3',
  'in progress': 'BFE5F4',
  'planned': 'F7C9A0'
};

// ---- ENTRY POINT ------------------------------------------------------------
// Emails an already-generated slide image (base64 PNG, as produced by
// handleGenerateSlideImage_ above) as an attachment. Does NOT regenerate —
// the dashboard passes along the same bytes it's already showing in the
// modal, so this is just a mail-send, not another Drive/Slides round trip.
// NOTE: requires the Gmail send scope (https://www.googleapis.com/auth/gmail.send)
// to be granted — this is a new scope beyond what generateSlideImage needed,
// so the first live call after deploying this will likely need another
// "Authorization required" consent click, same as the Drive/Slides ones.
function handleSendSlideEmail_(payload) {
  try {
    var projectKey = payload && payload.projectKey;
    var imageBase64 = payload && payload.imageBase64;
    var mimeType = (payload && payload.mimeType) || 'image/png';
    var recipient = (payload && payload.recipient) || 'sherif.salah@bupa.com.sa';
    if (!projectKey) throw new Error('projectKey is required');
    if (!imageBase64) throw new Error('imageBase64 is required');

    var bytes = Utilities.base64Decode(imageBase64);
    var filename = projectKey + '-status-slide.png';
    var blob = Utilities.newBlob(bytes, mimeType, filename);

    var subject = projectKey + ' — Status Slide';
    var body = 'Attached is the current status slide for ' + projectKey +
      ', generated from the Bupa PMO Portfolio Tracker on ' +
      Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd MMM yyyy HH:mm') + '.';

    GmailApp.sendEmail(recipient, subject, body, {
      attachments: [blob],
      name: 'Bupa PMO System'
    });

    return { ok: true, sentTo: recipient };
  } catch (err) {
    return { ok: false, error: String(err && err.message ? err.message : err) };
  }
}

function handleGenerateSlideImage_(payload) {
  var projectKey = payload && payload.projectKey;
  if (!projectKey) {
    return { ok: false, error: 'Missing projectKey' };
  }

  try {
    var ss = SpreadsheetApp.openById(SLIDE_IMAGE_SPREADSHEET_ID);
    var project = getRowByKey_(ss, 'Portfolio', 'Key', projectKey);
    if (!project) {
      return { ok: false, error: 'Project ' + projectKey + ' not found in Portfolio' };
    }
    var milestones = getRowsByKey_(ss, 'Milestones', 'Project Key', projectKey);
    var raidItems = getRowsByKey_(ss, 'RAID Log', 'Project Key', projectKey);

    var tokens = buildTokens_(project, milestones, raidItems);

    // Work on a scratch copy so concurrent clicks (different users/projects)
    // never collide on the same presentation file.
    var copyFile = DriveApp.getFileById(SLIDE_TEMPLATE_PRESENTATION_ID)
      .makeCopy('tmp-slide-' + projectKey + '-' + Date.now());
    var copyId = copyFile.getId();

    try {
      var pres = SlidesApp.openById(copyId);
      var slide = pres.getSlides()[0];

      applyStatusFormatting_(slide, tokens);
      replaceAllTokens_(pres, tokens);
      fitTitleFontSize_(slide, tokens['TITLE']);
      setProgressBarWidth_(slide, tokens._progressPct);
      pres.saveAndClose();

      var pngBytes = exportSlidePng_(copyId, slide.getObjectId());
      var base64 = Utilities.base64Encode(pngBytes);

      return {
        ok: true,
        projectKey: projectKey,
        generatedAt: new Date().toISOString(),
        mimeType: 'image/png',
        imageBase64: base64
      };
    } finally {
      // Always clean up the scratch copy, success or failure.
      DriveApp.getFileById(copyId).setTrashed(true);
    }
  } catch (err) {
    return { ok: false, error: String(err && err.message || err) };
  }
}

// ---- SHEET READING HELPERS --------------------------------------------------
function sheetAsObjects_(ss, sheetName) {
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) return [];
  var values = sheet.getDataRange().getValues();
  if (values.length < 1) return [];
  var headers = values[0];
  var rows = [];
  for (var i = 1; i < values.length; i++) {
    var row = values[i];
    var obj = {};
    for (var c = 0; c < headers.length; c++) {
      obj[headers[c]] = row[c];
    }
    rows.push(obj);
  }
  return rows;
}

function getRowByKey_(ss, sheetName, keyColumn, keyValue) {
  var rows = sheetAsObjects_(ss, sheetName);
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][keyColumn]).trim() === String(keyValue).trim()) return rows[i];
  }
  return null;
}

function getRowsByKey_(ss, sheetName, keyColumn, keyValue) {
  var rows = sheetAsObjects_(ss, sheetName);
  return rows.filter(function (r) {
    return String(r[keyColumn]).trim() === String(keyValue).trim();
  });
}

// ---- FORMATTING HELPERS ------------------------------------------------------
function truncate_(text, maxLen) {
  text = String(text == null ? '' : text);
  if (text.length <= maxLen) return text;
  return text.slice(0, maxLen - 1).trim() + '…';
}

function fmtDate_(v) {
  if (!v) return '';
  if (Object.prototype.toString.call(v) === '[object Date]') {
    return Utilities.formatDate(v, Session.getScriptTimeZone(), 'dd-MMM-yy');
  }
  return String(v);
}

// Normalizes a Progress cell to a whole-number percent (0-100). Google Sheets
// stores a Percentage-formatted cell as a raw fraction (63% -> 0.63), which
// Apps Script's getValues() returns as-is (no "%" sign, no *100) — unlike the
// Sheets API's FORMATTED_VALUE render option, which would show "63%". A cell
// typed as plain text ("63%") comes through with the "%" sign intact. Handle
// both: strip a literal "%" if present and use the number as-is; otherwise,
// if it's a bare fraction (<=1), scale it up to a percent.
function toPercentNumber_(v) {
  if (v === '' || v === null || v === undefined) return 0;
  var s = String(v).trim();
  var hadPercent = s.indexOf('%') !== -1;
  s = s.replace('%', '').trim();
  var n = parseFloat(s);
  if (isNaN(n)) return 0;
  if (!hadPercent && Math.abs(n) <= 1) n = n * 100;
  return Math.round(n);
}

function fmtPct_(v) {
  if (v === '' || v === null || v === undefined) return '0%';
  return toPercentNumber_(v) + '%';
}

// Pull the granular status word out of RAID Notes ("Status: In Progress"),
// falling back to the sheet's own binary Open/Closed Status column.
function raidDisplayStatus_(r) {
  var notes = String(r['Notes'] || '');
  var m = notes.match(/Status:\s*(.+)/i);
  if (m) return m[1].trim();
  var raw = String(r['Status'] || '').trim();
  if (/^closed$/i.test(raw)) return 'Complete';
  if (/^open$/i.test(raw)) return 'In Progress';
  return raw || 'Open';
}

// ---- TOKEN BUILDING -----------------------------------------------------------
function buildTokens_(project, milestones, raidItems) {
  var t = {};
  var key = project['Key'];
  var titleProj = project['Project'] || '';
  t['TITLE'] = key + (titleProj ? (' | ' + titleProj) : '');
  t['REPORT_DATE'] = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd MMM yyyy').toUpperCase();
  t['OVERVIEW'] = String(project['Overview'] || '').replace(/\[Placeholder[^\]]*\]\s*/gi, '');
  t['IMPACTED_SYSTEM'] = project['Impacted Systems'] || '—';
  t['STATUS'] = project['Status'] || '—';
  var quarter = project['Quarter'] || '';
  var year = project['Year'] || '';
  t['TARGET_DELIVERY'] = (quarter || year) ? (String(quarter) + ' ' + String(year)).trim() : 'TBC';
  t['BUSINESS_SPOC'] = project['Business SPOC'] || '—';
  t['IMPACTED_FUNCTION'] = project['Function'] || '—';
  t['PRODUCT_LEAD'] = project['Project Lead'] || '—';
  t['BUSINESS_ANALYST'] = project['Business/System Analyst'] || '—';
  t['PROJECT_MANAGER'] = project['Project Manager'] || '—';
  var goLiveTbc = /^(yes|true|y|1)$/i.test(String(project['Go Live TBC'] || '').trim());
  t['GO_LIVE_DATE'] = goLiveTbc ? 'TBC' : (project['Go Live Date'] ? fmtDate_(project['Go Live Date']) : 'TBC');
  t['_progressPct'] = toPercentNumber_(project['Progress']);
  t['PROGRESS_PCT'] = String(t['_progressPct']);

  // ---- Milestones (cap at MILESTONES_ROW_CAP rows) ----
  var realRows = Math.min(milestones.length, MILESTONES_ROW_CAP - (milestones.length > MILESTONES_ROW_CAP ? 1 : 0));
  for (var i = 1; i <= MILESTONES_ROW_CAP; i++) {
    var p = 'M' + i + '_';
    if (i <= realRows) {
      var m = milestones[i - 1];
      t[p + 'NAME'] = i + '. ' + (m['Milestone / Phase'] || '');
      t[p + 'PSTART'] = fmtDate_(m['Planned Start']);
      t[p + 'PEND'] = fmtDate_(m['Planned End']);
      t[p + 'ASTART'] = fmtDate_(m['Actual Start']);
      t[p + 'AEND'] = fmtDate_(m['Actual End']);
      t[p + 'PROGRESS'] = fmtPct_(m['Progress']);
      t[p + 'STATUS'] = m['Status'] || 'Not Started';
      t[p + 'OWNER'] = m['Owner'] || '';
      t[p + 'REMARKS'] = truncate_(m['Notes'], 70);
    } else if (i === MILESTONES_ROW_CAP && milestones.length > MILESTONES_ROW_CAP) {
      var remaining = milestones.length - (MILESTONES_ROW_CAP - 1);
      t[p + 'NAME'] = '+ ' + remaining + ' additional milestone(s) — see full tracker';
      t[p + 'PSTART'] = ''; t[p + 'PEND'] = ''; t[p + 'ASTART'] = ''; t[p + 'AEND'] = '';
      t[p + 'PROGRESS'] = ''; t[p + 'STATUS'] = ''; t[p + 'OWNER'] = ''; t[p + 'REMARKS'] = '';
    } else if (milestones.length === 0 && i === 1) {
      t[p + 'NAME'] = 'No milestones have been logged for this project yet.';
      t[p + 'PSTART'] = '–'; t[p + 'PEND'] = '–'; t[p + 'ASTART'] = '–'; t[p + 'AEND'] = '–';
      t[p + 'PROGRESS'] = '–'; t[p + 'STATUS'] = 'Not Started'; t[p + 'OWNER'] = '–'; t[p + 'REMARKS'] = '';
    } else {
      t[p + 'NAME'] = ''; t[p + 'PSTART'] = ''; t[p + 'PEND'] = ''; t[p + 'ASTART'] = ''; t[p + 'AEND'] = '';
      t[p + 'PROGRESS'] = ''; t[p + 'STATUS'] = ''; t[p + 'OWNER'] = ''; t[p + 'REMARKS'] = '';
    }
  }

  // ---- RAID Log (cap at RAID_ROW_CAP rows) ----
  var realRaid = Math.min(raidItems.length, RAID_ROW_CAP - (raidItems.length > RAID_ROW_CAP ? 1 : 0));
  for (var j = 1; j <= RAID_ROW_CAP; j++) {
    var rp = 'R' + j + '_';
    if (j <= realRaid) {
      var r = raidItems[j - 1];
      t[rp + 'DESC'] = r['Description'] || '';
      t[rp + 'TYPE'] = r['Type'] || '';
      t[rp + 'STATUS'] = raidDisplayStatus_(r);
      t[rp + 'OWNER'] = r['Owner'] || '';
      t[rp + 'DUE'] = fmtDate_(r['Due']);
      t[rp + 'ACTION'] = truncate_(r['Mitigation / Action'], 90);
    } else if (j === RAID_ROW_CAP && raidItems.length > RAID_ROW_CAP) {
      var remainingR = raidItems.length - (RAID_ROW_CAP - 1);
      t[rp + 'DESC'] = '+ ' + remainingR + ' additional RAID item(s) — see full tracker';
      t[rp + 'TYPE'] = ''; t[rp + 'STATUS'] = ''; t[rp + 'OWNER'] = ''; t[rp + 'DUE'] = ''; t[rp + 'ACTION'] = '';
    } else if (raidItems.length === 0 && j === 1) {
      t[rp + 'DESC'] = 'No RAID items have been logged for this project yet.';
      t[rp + 'TYPE'] = '–'; t[rp + 'STATUS'] = ''; t[rp + 'OWNER'] = '–'; t[rp + 'DUE'] = '–'; t[rp + 'ACTION'] = '';
    } else {
      t[rp + 'DESC'] = ''; t[rp + 'TYPE'] = ''; t[rp + 'STATUS'] = ''; t[rp + 'OWNER'] = ''; t[rp + 'DUE'] = ''; t[rp + 'ACTION'] = '';
    }
  }

  return t;
}

// ---- SLIDE FILLING ------------------------------------------------------------
// Generic text substitution across every shape and table cell in one call.
function replaceAllTokens_(pres, tokens) {
  Object.keys(tokens).forEach(function (key) {
    if (key.indexOf('_') === 0) return; // skip internal (_progressPct) entries
    var value = tokens[key];
    pres.replaceAllText('{{' + key + '}}', value == null ? '' : String(value));
  });
}

// Status-cell coloring must happen BEFORE replaceAllTokens_ runs the plain
// text substitution, so we still have direct references to the right cells.
// We find them by table shape (column count) + row index, independent of the
// generic text replace that happens right after.
function applyStatusFormatting_(slide, tokens) {
  var tables = slide.getTables();
  var milestonesTable = null, raidTable = null;
  tables.forEach(function (tbl) {
    var cols = tbl.getNumColumns();
    if (cols === 9) milestonesTable = tbl;
    if (cols === 6) raidTable = tbl;
  });

  if (milestonesTable) {
    var mRows = Math.min(milestonesTable.getNumRows() - 1, MILESTONES_ROW_CAP);
    for (var i = 1; i <= mRows; i++) {
      var status = String(tokens['M' + i + '_STATUS'] || '').toLowerCase();
      var color = MILESTONE_STATUS_COLOR[status];
      if (color) {
        var cell = milestonesTable.getCell(i, 6);
        cell.getText().getTextStyle().setForegroundColor('#' + color);
      }
    }
  }

  if (raidTable) {
    var rRows = Math.min(raidTable.getNumRows() - 1, RAID_ROW_CAP);
    for (var j = 1; j <= rRows; j++) {
      var rstatus = String(tokens['R' + j + '_STATUS'] || '').toLowerCase();
      var fill = RAID_STATUS_FILL[rstatus];
      var cell2 = raidTable.getCell(j, 2);
      if (fill) {
        cell2.getFill().setSolidFill('#' + fill);
      } else {
        cell2.getFill().setSolidFill('#FFFFFF');
      }
    }
  }
}

// IMPORTANT: shape.name set in python-pptx (ProgressTrackBar/ProgressFillBar)
// does NOT survive the PPTX -> Google Slides conversion — Slides drops it
// entirely (confirmed by reading the converted template back via the Slides
// API: every pageElement comes back with no .title/.description carrying the
// original name). getName() lookups below would silently no-op on every
// single request, so the bars are addressed directly by object ID instead.
// These IDs are stable: duplicating the template (DriveApp makeCopy, which is
// exactly what handleGenerateSlideImage_ does for every scratch copy) keeps
// every internal Slides object ID unchanged — verified by comparing the
// master template's IDs against a fresh copy's IDs; they matched exactly.
// If the master template (SLIDE_TEMPLATE_PRESENTATION_ID) is ever rebuilt
// and re-uploaded from scratch, re-check these two IDs before relying on them
// — a thumbnail render after any template change is the quick way to verify.
var PROGRESS_TRACK_BAR_ID = 'p1_i9103';
var PROGRESS_FILL_BAR_ID = 'p1_i9104';
var PROGRESS_TRACK_WIDTH_PT = 151.2; // track bar's fixed width in the template, ~2.10in

function setProgressBarWidth_(slide, pct) {
  var fillBar;
  try {
    fillBar = slide.getPageElementById(PROGRESS_FILL_BAR_ID).asShape();
  } catch (e) {
    return; // template changed / IDs stale — skip rather than throw
  }
  var clamped = Math.max(0, Math.min(100, pct));
  var newWidth = Math.max(1, PROGRESS_TRACK_WIDTH_PT * (clamped / 100));
  fillBar.setWidth(newWidth);
}

// ----------------------------------------------------------------------------
// GO LIVE DATE box — template geometry notes (no code reads these at runtime;
// {{GO_LIVE_DATE}} is just a plain token substituted by replaceAllTokens_).
// Recorded here because the three shapes around this cluster are easy to
// mix up and a wrong one was targeted once, which hid the value entirely:
//   - p1_i51: the "GO LIVE DATE" LABEL bar (light-blue background, navy text
//     "GO LIVE DATE"). Sits on TOP of the upper portion of the navy box below.
//   - p1_i27: the actual dark-navy highlight BOX (background fill only, no
//     text of its own). This is what reads as "the navy box" visually.
//   - p1_i28: the VALUE text shape (contains the {{GO_LIVE_DATE}} token,
//     white text, MIDDLE-aligned). This must be positioned so its vertical
//     center falls in the portion of p1_i27 NOT covered by p1_i51 — i.e.
//     below p1_i51's bottom edge — or the white text renders over p1_i51's
//     light-blue fill and becomes nearly invisible (low contrast), or gets
//     z-order-covered by it if p1_i28 isn't in front.
// Fixed (2026-12-19) by repositioning p1_i28 via Slides API
// updatePageElementTransform to translateY=1,957,071 EMU, scaleY=0.08
// (translateX/scaleX unchanged — horizontal centering was already fine),
// landing it centered in the exposed navy strip below the label bar, and by
// bringing p1_i28 to front (updatePageElementsZOrder, BRING_TO_FRONT) so it
// always paints over p1_i51/p1_i27 regardless of future template edits.
// ----------------------------------------------------------------------------

// The TITLE box ("PMO-xxxx | <project name>") is a single line in the
// template at its default 20.4pt, but a long project name wraps onto a
// second line and bleeds into the "PROJECT STATUS REPORT" subtitle right
// below it, since the box's height is fixed (autofit off). Rather than
// resizing the template box (which risks colliding with the logo artwork
// baked into the slide background image), shrink the font just enough that
// the title's estimated rendered width fits within the box on one line.
// TITLE_SHAPE_ID's box is ~561pt wide in the template; 540pt below already
// backs off for the shape's internal left/right text insets.
var TITLE_SHAPE_ID = 'p1_i2';
var TITLE_BOX_USABLE_WIDTH_PT = 540;
var TITLE_MAX_FONT_PT = 20.4;   // template's original/default size — short titles are untouched
var TITLE_MIN_FONT_PT = 12;     // floor so an extreme-length title stays readable rather than vanishing
var TITLE_CHAR_WIDTH_FACTOR = 0.49; // conservative avg glyph width for bold Calibri, as a fraction of font size

function fitTitleFontSize_(slide, titleText) {
  var shape;
  try {
    shape = slide.getPageElementById(TITLE_SHAPE_ID).asShape();
  } catch (e) {
    return; // template changed / ID stale — skip rather than throw
  }
  var len = String(titleText || '').length;
  if (!len) return;
  var fitSize = TITLE_BOX_USABLE_WIDTH_PT / (len * TITLE_CHAR_WIDTH_FACTOR);
  var fontSize = Math.max(TITLE_MIN_FONT_PT, Math.min(TITLE_MAX_FONT_PT, fitSize));
  shape.getText().getTextStyle().setFontSize(fontSize);
}

// ---- PNG EXPORT VIA SLIDES API THUMBNAIL ENDPOINT ------------------------------
function exportSlidePng_(presentationId, pageObjectId) {
  var url = 'https://slides.googleapis.com/v1/presentations/' + presentationId +
    '/pages/' + pageObjectId + '/thumbnail' +
    '?thumbnailProperties.mimeType=PNG&thumbnailProperties.thumbnailSize=LARGE';
  var resp = UrlFetchApp.fetch(url, {
    method: 'get',
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
    muteHttpExceptions: true
  });
  if (resp.getResponseCode() !== 200) {
    throw new Error('Thumbnail export failed: ' + resp.getContentText());
  }
  var contentUrl = JSON.parse(resp.getContentText()).contentUrl;
  var imgResp = UrlFetchApp.fetch(contentUrl, { muteHttpExceptions: true });
  if (imgResp.getResponseCode() !== 200) {
    throw new Error('Thumbnail fetch failed: ' + imgResp.getResponseCode());
  }
  return imgResp.getContent(); // byte array
}

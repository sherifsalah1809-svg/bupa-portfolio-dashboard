/**
 * Bupa PMO System — backend API bound to the Bupa Project Portfolio Tracker spreadsheet.
 * Deploy as a Web App (Execute as: Me, Who has access: Anyone) and paste the resulting
 * /exec URL into APPS_SCRIPT_URL in the dashboard's index.html.
 *
 * Author: Sherif Salah
 */

var SHEETS = {
  "Portfolio": { idCol: "Key", prefix: "PMO-", numericId: true },
  "Milestones": { idCol: "Row ID", prefix: "MS-", numericId: false },
  "RAID Log": { idCol: "Row ID", prefix: "RA-", numericId: false },
  "Stakeholders": { idCol: null, prefix: null, numericId: false },
  "Slide Requests": { idCol: "Row ID", prefix: "SR-", numericId: false }
};

function getSheet_(name) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(name);
  if (!sh) throw new Error("Unknown sheet: " + name);
  return sh;
}

function readAll_(name) {
  var sh = getSheet_(name);
  var values = sh.getDataRange().getValues();
  var headers = values[0];
  var rows = [];
  for (var i = 1; i < values.length; i++) {
    var row = values[i];
    var obj = {};
    var blank = true;
    for (var c = 0; c < headers.length; c++) {
      var h = headers[c];
      if (!h) continue;
      var v = row[c];
      if (v instanceof Date) {
        v = Utilities.formatDate(v, Session.getScriptTimeZone(), "yyyy-MM-dd");
      }
      obj[h] = v;
      if (v !== "" && v != null) blank = false;
    }
    if (!blank) {
      obj._row = i + 1; // 1-based sheet row number
      rows.push(obj);
    }
  }
  return { headers: headers, rows: rows };
}

function nextId_(name) {
  var cfg = SHEETS[name];
  var data = readAll_(name);
  if (cfg.numericId) {
    var max = 0;
    data.rows.forEach(function (r) {
      var k = String(r[cfg.idCol] || "");
      var m = k.match(/(\d+)$/);
      if (m) max = Math.max(max, parseInt(m[1], 10));
    });
    return cfg.prefix + (max + 1);
  } else {
    var maxN = 0;
    data.rows.forEach(function (r) {
      var k = String(r[cfg.idCol] || "");
      var m = k.match(/^[A-Z]+-0*(\d+)$/);
      if (m) maxN = Math.max(maxN, parseInt(m[1], 10));
    });
    var n = maxN + 1;
    var padded = ("000" + n).slice(-3);
    return cfg.prefix + padded;
  }
}

function findRowIndex_(name, id) {
  var cfg = SHEETS[name];
  var data = readAll_(name);
  for (var i = 0; i < data.rows.length; i++) {
    if (String(data.rows[i][cfg.idCol]) === String(id)) return data.rows[i]._row;
  }
  return -1;
}

function createRow_(name, fields) {
  var sh = getSheet_(name);
  var cfg = SHEETS[name];
  var headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  var id = fields[cfg.idCol] || nextId_(name);
  fields[cfg.idCol] = id;
  var rowArr = headers.map(function (h) { return fields.hasOwnProperty(h) ? fields[h] : ""; });
  sh.appendRow(rowArr);
  return id;
}

function updateRow_(name, id, fields) {
  var sh = getSheet_(name);
  var headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  var rowNum = findRowIndex_(name, id);
  if (rowNum < 0) throw new Error("Row not found: " + id);
  headers.forEach(function (h, idx) {
    if (fields.hasOwnProperty(h)) {
      sh.getRange(rowNum, idx + 1).setValue(fields[h]);
    }
  });
  return true;
}

function deleteRow_(name, id) {
  var sh = getSheet_(name);
  var rowNum = findRowIndex_(name, id);
  if (rowNum < 0) throw new Error("Row not found: " + id);
  sh.deleteRow(rowNum);
  return true;
}

function deleteProjectCascade_(key) {
  deleteAllForProject_("Milestones", key);
  deleteAllForProject_("RAID Log", key);
  deleteRow_("Portfolio", key);
}

function deleteAllForProject_(name, key) {
  var sh = getSheet_(name);
  var data = readAll_(name);
  var rowsToDelete = data.rows
    .filter(function (r) { return String(r["Project Key"]) === String(key); })
    .map(function (r) { return r._row; })
    .sort(function (a, b) { return b - a; }); // delete bottom-up
  rowsToDelete.forEach(function (rn) { sh.deleteRow(rn); });
}

function jsonOut_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// ======== Microsoft Graph OAuth2 (personal OneDrive, delegated) ========
function getMicrosoftService_() {
  var props = PropertiesService.getScriptProperties();
  return OAuth2.createService("Microsoft")
    .setAuthorizationBaseUrl("https://login.microsoftonline.com/consumers/oauth2/v2.0/authorize")
    .setTokenUrl("https://login.microsoftonline.com/consumers/oauth2/v2.0/token")
    .setClientId(props.getProperty("MS_CLIENT_ID"))
    .setClientSecret(props.getProperty("MS_CLIENT_SECRET"))
    .setCallbackFunction("authCallback")
    .setPropertyStore(props)
    .setScope("Files.ReadWrite offline_access")
    .setParam("response_mode", "query")
    .setParam("prompt", "consent");
}

function authCallback(request) {
  var service = getMicrosoftService_();
  var authorized = service.handleCallback(request);
  if (authorized) {
    return HtmlService.createHtmlOutput(
      "<p>Success — Microsoft Graph access granted for the Bupa PMO slide worker.</p>" +
      "<p>You can close this tab and go back to the dashboard.</p>"
    );
  }
  return HtmlService.createHtmlOutput("<p>Access denied. Close this tab and ask Claude to try again.</p>");
}

function msAuthHeaders_() {
  var service = getMicrosoftService_();
  if (!service.hasAccess()) {
    throw new Error("Not authorized with Microsoft Graph yet — open the Apps Script /exec?action=authorize URL once and sign in.");
  }
  return { Authorization: "Bearer " + service.getAccessToken() };
}

// ======== PPTX slide generation engine (in-place OneDrive edit, no Claude in the loop) ========

var STATUS_COLORS_ = {
  "Completed": "2E8B57",
  "On-Track": "B8860B",
  "In Progress": "B8860B",
  "Not Started": "6B7280",
  "At Risk": "C0392B",
  "Delayed": "C0392B"
};
var TYPE_COLORS_ = { "Risk": "C0392B", "Issue": "B8860B" };
var LIKELIHOOD_COLORS_ = { "High": "C00000", "Medium": "B8860B", "Low": "2E8B57" };

function escXml_(s) {
  return String(s == null ? "" : s)
    .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}

// ---- zip helpers ----
function unzipToMap_(blob) {
  blob = blob.setContentType("application/zip");
  var blobs = Utilities.unzip(blob);
  var map = {};
  var order = [];
  blobs.forEach(function (b) {
    map[b.getName()] = b;
    order.push(b.getName());
  });
  return { map: map, order: order };
}

function rezip_(pkg) {
  var blobs = pkg.order.map(function (name) { return pkg.map[name]; });
  return Utilities.zip(blobs, "out.pptx");
}

function getText_(pkg, name) {
  return pkg.map[name].getDataAsString("UTF-8");
}

function setText_(pkg, name, newText) {
  pkg.map[name] = Utilities.newBlob(newText, "application/xml", name);
}

function getBytes_(pkg, name) {
  return pkg.map[name].getBytes();
}

function setBytes_(pkg, name, bytes, contentType) {
  pkg.map[name] = Utilities.newBlob(bytes, contentType || "application/octet-stream", name);
}

// ---- relationship resolution ----
function resolveRelTarget_(relsXml, relType) {
  var re = new RegExp('<Relationship Id="[^"]*" Type="[^"]*' + relType + '" Target="([^"]*)"', '');
  var m = re.exec(relsXml);
  return m ? m[1] : null;
}

function joinRelPath_(basePath, target) {
  // basePath e.g. "ppt/slides/slide7.xml" ; target e.g. "../charts/chart6.xml"
  var baseDir = basePath.split("/").slice(0, -1); // ["ppt","slides"]
  var parts = target.split("/");
  parts.forEach(function (p) {
    if (p === "..") baseDir.pop();
    else if (p === ".") { /* skip */ }
    else baseDir.push(p);
  });
  return baseDir.join("/");
}

function findSlidePath_(pkg) {
  var names = pkg.order.filter(function (n) { return /^ppt\/slides\/slide\d+\.xml$/.test(n); });
  if (names.length !== 1) throw new Error("Expected exactly one slide, found " + names.length);
  return names[0];
}

// ---- shape splitting (ported 1:1 from validated Python prototype) ----
function splitTopLevelShapes_(xml) {
  var tagNames = ["p:sp", "p:graphicFrame", "p:pic", "p:grpSp", "p:cxnSp"];
  var startRe = new RegExp("<(" + tagNames.join("|") + ")(?=[ >])", "g");
  var results = [];
  var idx = 0;
  while (true) {
    startRe.lastIndex = idx;
    var mstart = startRe.exec(xml);
    if (!mstart) break;
    var tagname = mstart[1];
    var start = mstart.index;
    var openRe = new RegExp("<" + tagname + "(?=[ >])", "g");
    var closeRe = new RegExp("</" + tagname + ">", "g");
    var depth = 0;
    var pos2 = start;
    var end = -1;
    while (true) {
      openRe.lastIndex = pos2;
      closeRe.lastIndex = pos2;
      var om = openRe.exec(xml);
      var cm = closeRe.exec(xml);
      if (om && om.index < cm.index) {
        depth += 1;
        pos2 = om.index + om[0].length;
      } else {
        depth -= 1;
        pos2 = cm.index + cm[0].length;
        if (depth === 0) { end = pos2; break; }
      }
    }
    results.push({ tag: tagname, start: start, end: end });
    idx = end;
  }
  return results;
}

function setShapeText_(shapeXml, newText) {
  var paraRe = /<a:p>[\s\S]*?<\/a:p>/g;
  var paras = [];
  var m;
  while ((m = paraRe.exec(shapeXml))) paras.push({ start: m.index, end: m.index + m[0].length, text: m[0] });
  if (paras.length === 0) return shapeXml;
  var out = shapeXml;
  var done = false;
  for (var pi = paras.length - 1; pi >= 0; pi--) {
    var p = paras[pi];
    var pXml = p.text;
    var runRe = /<a:r>[\s\S]*?<\/a:r>/g;
    var runs = [];
    var rm;
    while ((rm = runRe.exec(pXml))) runs.push({ start: rm.index, end: rm.index + rm[0].length, text: rm[0] });
    if (runs.length > 0 && !done) {
      var newP = pXml;
      for (var ri = runs.length - 1; ri >= 0; ri--) {
        var rXml = runs[ri].text;
        var newR;
        if (ri === 0) {
          if (/<a:t>/.test(rXml)) {
            newR = rXml.replace(/<a:t>[\s\S]*?<\/a:t>/, "<a:t>" + escXml_(newText) + "</a:t>");
          } else {
            newR = rXml.replace(/<\/a:rPr>/, "</a:rPr><a:t>" + escXml_(newText) + "</a:t>");
          }
        } else {
          newR = rXml.replace(/<a:t>[\s\S]*?<\/a:t>/, "<a:t></a:t>");
        }
        newP = newP.slice(0, runs[ri].start) + newR + newP.slice(runs[ri].end);
      }
      out = out.slice(0, p.start) + newP + out.slice(p.end);
      done = true;
    } else if (runs.length > 0) {
      var newP2 = pXml;
      for (var rj = runs.length - 1; rj >= 0; rj--) {
        var rXml2 = runs[rj].text;
        var newR2 = rXml2.replace(/<a:t>[\s\S]*?<\/a:t>/, "<a:t></a:t>");
        newP2 = newP2.slice(0, runs[rj].start) + newR2 + newP2.slice(runs[rj].end);
      }
      out = out.slice(0, p.start) + newP2 + out.slice(p.end);
    }
  }
  return out;
}

function setCellText_(cellXml, newText, colorHex) {
  var paraRe = /<a:p>[\s\S]*?<\/a:p>/g;
  var paras = [];
  var m;
  while ((m = paraRe.exec(cellXml))) paras.push({ start: m.index, end: m.index + m[0].length, text: m[0] });
  if (paras.length === 0) return cellXml;
  var first = paras[0];
  var pXml = first.text;
  var runRe = /<a:r>[\s\S]*?<\/a:r>/g;
  var runs = [];
  var rm;
  while ((rm = runRe.exec(pXml))) runs.push({ start: rm.index, end: rm.index + rm[0].length, text: rm[0] });
  var newP;
  if (runs.length > 0) {
    var firstRun = runs[0].text;
    var newRun = firstRun.replace(/<a:t>[\s\S]*?<\/a:t>/, "<a:t>" + escXml_(newText) + "</a:t>");
    if (colorHex) {
      if (/<a:solidFill>/.test(newRun.split("<a:t>")[0])) {
        newRun = newRun.replace(/(<a:rPr[^>]*>)([\s\S]*?)<a:solidFill>[\s\S]*?<\/a:solidFill>/,
          "$1$2<a:solidFill><a:srgbClr val=\"" + colorHex + "\"/></a:solidFill>");
      } else {
        newRun = newRun.replace(/<a:rPr([^>]*)\/>/, "<a:rPr$1><a:solidFill><a:srgbClr val=\"" + colorHex + "\"/></a:solidFill></a:rPr>");
      }
    }
    newP = pXml.slice(0, runs[0].start) + newRun + pXml.slice(runs[0].end);
    // drop any extra runs beyond the first (re-scan newP for runs, remove runs[1:])
    var extraRe = /<a:r>[\s\S]*?<\/a:r>/g;
    var extras = [];
    var em;
    while ((em = extraRe.exec(newP))) extras.push({ start: em.index, end: em.index + em[0].length });
    for (var ei = extras.length - 1; ei >= 1; ei--) {
      newP = newP.slice(0, extras[ei].start) + newP.slice(extras[ei].end);
    }
  } else {
    newP = pXml;
  }
  var newCell = cellXml.slice(0, first.start) + newP + cellXml.slice(first.end);
  // drop any paragraphs after the first
  var remRe = /<a:p>[\s\S]*?<\/a:p>/g;
  var rems = [];
  var rm2;
  while ((rm2 = remRe.exec(newCell))) rems.push({ start: rm2.index, end: rm2.index + rm2[0].length });
  for (var pj = rems.length - 1; pj >= 1; pj--) {
    newCell = newCell.slice(0, rems[pj].start) + newCell.slice(rems[pj].end);
  }
  return newCell;
}

/**
 * dataRows: array of row-value-arrays
 * colorMaps: optional { colIdx: { value: hexColor } } applied per cell
 */
function fillTable_(tableFrameXml, headerRows, dataRows, colorMaps) {
  var rowRe = /<a:tr[ >][\s\S]*?<\/a:tr>/g;
  var rows = [];
  var m;
  while ((m = rowRe.exec(tableFrameXml))) rows.push({ start: m.index, end: m.index + m[0].length, text: m[0] });
  var header = rows.slice(0, headerRows);
  var existingData = rows.slice(headerRows);
  var templateXml = existingData.length ? existingData[existingData.length - 1].text : rows[rows.length - 1].text;

  var cellRe = /<a:tc>[\s\S]*?<\/a:tc>/g;
  var newRowsXml = dataRows.map(function (vals) {
    var rowXml = templateXml;
    var cells = [];
    var cm;
    cellRe.lastIndex = 0;
    while ((cm = cellRe.exec(rowXml))) cells.push({ start: cm.index, end: cm.index + cm[0].length, text: cm[0] });
    for (var ci = cells.length - 1; ci >= 0; ci--) {
      var v = ci < vals.length ? vals[ci] : "";
      var color = null;
      if (colorMaps && colorMaps[ci]) color = colorMaps[ci][v] || null;
      var newCell = setCellText_(cells[ci].text, v, color);
      rowXml = rowXml.slice(0, cells[ci].start) + newCell + rowXml.slice(cells[ci].end);
    }
    return rowXml;
  });

  var start, end;
  if (existingData.length) {
    start = existingData[0].start;
    end = existingData[existingData.length - 1].end;
  } else {
    start = end = rows.length ? rows[rows.length - 1].end : 0;
  }
  var newTableXml = tableFrameXml.slice(0, start) + newRowsXml.join("") + tableFrameXml.slice(end);

  // adjust xfrm cy to roughly match new total row height (best-effort, overflow risk accepted)
  var hMatch = /<a:tr h="(\d+)"/.exec(templateXml);
  var rowH = hMatch ? parseInt(hMatch[1], 10) : 300000;
  var headerH = 0;
  header.forEach(function (hr) {
    var hm = /<a:tr h="(\d+)"/.exec(hr.text);
    if (hm) headerH += parseInt(hm[1], 10);
  });
  var totalH = headerH + rowH * dataRows.length;
  newTableXml = newTableXml.replace(/(<p:xfrm><a:off[^/]*\/><a:ext cx="\d+" cy=")\d+("\/><\/p:xfrm>)/,
    "$1" + totalH + "$2");
  return newTableXml;
}

function applyShapeText_(treeXml, shapeIdx, newText) {
  var shapes = splitTopLevelShapes_(treeXml);
  var s = shapes[shapeIdx];
  var old = treeXml.slice(s.start, s.end);
  var updated = setShapeText_(old, newText);
  return treeXml.slice(0, s.start) + updated + treeXml.slice(s.end);
}

function shapeText_(treeXml, shapeIdx) {
  var shapes = splitTopLevelShapes_(treeXml);
  var s = shapes[shapeIdx];
  var xml = treeXml.slice(s.start, s.end);
  var texts = [];
  var tm, tRe = /<a:t>([\s\S]*?)<\/a:t>/g;
  while ((tm = tRe.exec(xml))) texts.push(tm[1]);
  return texts.join("");
}

// ---- Graph API: resolve a OneDrive sharing URL to {driveId, itemId} ----
function resolveShareToDriveItem_(shareUrl) {
  var b64 = Utilities.base64EncodeWebSafe(shareUrl).replace(/=+$/, "");
  var shareId = "u!" + b64;
  var resp = UrlFetchApp.fetch("https://graph.microsoft.com/v1.0/shares/" + shareId + "/driveItem", {
    headers: msAuthHeaders_(),
    muteHttpExceptions: true
  });
  if (resp.getResponseCode() >= 300) throw new Error("Graph shares lookup failed: " + resp.getContentText());
  var item = JSON.parse(resp.getContentText());
  return { driveId: item.parentReference.driveId, itemId: item.id, webUrl: item.webUrl };
}

function graphDownloadContent_(driveId, itemId) {
  var metaResp = UrlFetchApp.fetch(
    "https://graph.microsoft.com/v1.0/drives/" + driveId + "/items/" + itemId,
    { headers: msAuthHeaders_(), muteHttpExceptions: true });
  if (metaResp.getResponseCode() >= 300) throw new Error("Graph metadata lookup failed: " + metaResp.getContentText());
  var meta = JSON.parse(metaResp.getContentText());
  var downloadUrl = meta["@microsoft.graph.downloadUrl"];
  if (!downloadUrl) throw new Error("No download URL in Graph metadata response");
  var resp = UrlFetchApp.fetch(downloadUrl, { muteHttpExceptions: true });
  if (resp.getResponseCode() >= 300) throw new Error("Graph download failed: " + resp.getResponseCode() + " " + resp.getContentText().slice(0,300));
  return resp.getBlob();
}

function graphUploadContent_(driveId, itemId, blob) {
  var headers = msAuthHeaders_();
  headers["Content-Type"] = "application/vnd.openxmlformats-officedocument.presentationml.presentation";
  var resp = UrlFetchApp.fetch(
    "https://graph.microsoft.com/v1.0/drives/" + driveId + "/items/" + itemId + "/content",
    { method: "put", headers: headers, payload: blob.getBytes(), muteHttpExceptions: true });
  if (resp.getResponseCode() >= 300) throw new Error("Graph upload failed: " + resp.getContentText());
  return JSON.parse(resp.getContentText());
}

// ---- ntfy push ----
function sendNtfy_(message, title) {
  try {
    UrlFetchApp.fetch("https://ntfy.sh/sherif-cowork-alerts-8x92k", {
      method: "post",
      payload: message,
      headers: title ? { Title: title } : {},
      muteHttpExceptions: true
    });
  } catch (e) { /* best effort, never block the main flow */ }
}

// ---- gather project data from the sheets ----
function pctToNumber_(v) {
  if (v === "" || v == null) return 0;
  var n = parseFloat(String(v).replace("%", ""));
  return isNaN(n) ? 0 : Math.round(n);
}

function fmtDateShort_(v) {
  if (!v) return "";
  var d = new Date(v);
  if (isNaN(d.getTime())) return String(v);
  return Utilities.formatDate(d, Session.getScriptTimeZone(), "dd-MMM-yyyy");
}

function buildProjectSlideData_(key) {
  var portfolio = readAll_("Portfolio").rows.filter(function (r) { return String(r["Key"]) === String(key); })[0];
  if (!portfolio) throw new Error("Project not found in Portfolio: " + key);

  var milestones = readAll_("Milestones").rows.filter(function (r) { return String(r["Project Key"]) === String(key); });
  var risks = readAll_("RAID Log").rows.filter(function (r) { return String(r["Project Key"]) === String(key); });

  var progress = pctToNumber_(portfolio["Progress"]);
  var brief = portfolio["Overview"] || portfolio["Notes / Next Action"] ||
    ("Project to deliver " + portfolio["Project"] + " for " + portfolio["Function"] + ", owned by " + portfolio["Business SPOC"] + ".");

  var currentPhase = "";
  var inProgress = milestones.filter(function (m) { return m["Status"] === "In Progress"; });
  var atRisk = milestones.filter(function (m) { return m["Status"] === "At Risk"; });
  var notStarted = milestones.filter(function (m) { return m["Status"] === "Not Started"; });
  if (inProgress.length) currentPhase = inProgress[0]["Milestone / Phase"];
  else if (atRisk.length) currentPhase = atRisk[0]["Milestone / Phase"];
  else if (notStarted.length) currentPhase = notStarted[0]["Milestone / Phase"];
  else if (milestones.length) currentPhase = milestones[milestones.length - 1]["Milestone / Phase"];

  var goLive = "TBC";
  if (milestones.length) {
    var lastEnd = milestones[milestones.length - 1]["Planned End"];
    if (lastEnd) goLive = fmtDateShort_(lastEnd) + " (TBC)";
  }

  var statusDate = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd MMM yyyy").toUpperCase();

  return {
    key: key,
    name: portfolio["Project"],
    spoc: portfolio["Business SPOC"],
    status: portfolio["Status"],
    progress: progress,
    brief: brief,
    goLive: goLive,
    currentPhase: currentPhase,
    statusDate: statusDate,
    milestones: milestones.map(function (m) {
      return [
        m["Milestone / Phase"] || "",
        m["Planned Start"] ? fmtDateShort_(m["Planned Start"]) : "",
        m["Planned End"] ? fmtDateShort_(m["Planned End"]) : "",
        (m["Progress"] || "0%"),
        m["Status"] || "",
        m["Owner"] || ""
      ];
    }),
    risks: risks.map(function (r) {
      return [
        r["Type"] || "",
        r["Description"] || "",
        r["Likelihood"] || "",
        r["Mitigation / Action"] || "",
        r["Owner"] || ""
      ];
    })
  };
}

// ---- main orchestrator ----
function generateSlideForProject_(key) {
  var portfolioRow = readAll_("Portfolio").rows.filter(function (r) { return String(r["Key"]) === String(key); })[0];
  if (!portfolioRow) throw new Error("Unknown project key: " + key);
  var shareUrl = portfolioRow["Project Slides URL"];
  if (!shareUrl) throw new Error("No Project Slides URL set for " + key + " — add one on the project first.");

  var data = buildProjectSlideData_(key);

  var loc = resolveShareToDriveItem_(shareUrl);
  var fileBlob = graphDownloadContent_(loc.driveId, loc.itemId);
  var pkg = unzipToMap_(fileBlob);

  var slidePath = findSlidePath_(pkg);
  var slideXml = getText_(pkg, slidePath);

  var treeMatch = /<p:spTree>([\s\S]*)<\/p:spTree>/.exec(slideXml);
  if (!treeMatch) throw new Error("Could not find spTree in slide XML");
  var tree = treeMatch[1];

  // sanity-check the expected template structure before mutating anything
  var expectHeaders = { 3: "PROJECT BRIEF", 6: "TENTATIVE GO-LIVE", 9: "OVERALL PROJECCT PROGRESS", 12: "KEY PROJECT MILESTONES", 13: "RISKS & ISSUES", 19: "CURRENT PROJECT PHASE" };
  Object.keys(expectHeaders).forEach(function (idxStr) {
    var idx = parseInt(idxStr, 10);
    var txt = shapeText_(tree, idx);
    if (txt.indexOf(expectHeaders[idxStr]) === -1) {
      throw new Error("Slide template layout for " + key + " doesn't match the expected structure (shape " + idx + " was '" + txt + "', expected to contain '" + expectHeaders[idxStr] + "'). Aborting to avoid corrupting the file.");
    }
  });

  tree = applyShapeText_(tree, 1, data.key + " I " + data.name);
  tree = applyShapeText_(tree, 4, data.brief);
  tree = applyShapeText_(tree, 7, data.goLive);
  tree = applyShapeText_(tree, 11, data.progress + "%");
  tree = applyShapeText_(tree, 15, "PROJECT STATUS — " + data.statusDate);
  tree = applyShapeText_(tree, 20, data.currentPhase);

  var shapes = splitTopLevelShapes_(tree);
  // risks table = shape 14
  var risksFrame = tree.slice(shapes[14].start, shapes[14].end);
  var newRisksFrame = fillTable_(risksFrame, 1, data.risks, {
    0: TYPE_COLORS_,
    2: LIKELIHOOD_COLORS_
  });
  tree = tree.slice(0, shapes[14].start) + newRisksFrame + tree.slice(shapes[14].end);

  shapes = splitTopLevelShapes_(tree);
  // milestones table = shape 17
  var mileFrame = tree.slice(shapes[17].start, shapes[17].end);
  var newMileFrame = fillTable_(mileFrame, 1, data.milestones, { 4: STATUS_COLORS_ });
  tree = tree.slice(0, shapes[17].start) + newMileFrame + tree.slice(shapes[17].end);

  var newSlideXml = slideXml.slice(0, treeMatch.index) + "<p:spTree>" + tree + "</p:spTree>" + slideXml.slice(treeMatch.index + treeMatch[0].length);
  setText_(pkg, slidePath, newSlideXml);

  // resolve chart + embedded workbook paths via relationships
  var slideRelsPath = slidePath.replace(/ppt\/slides\/(slide\d+\.xml)/, "ppt/slides/_rels/$1.rels");
  var slideRelsXml = getText_(pkg, slideRelsPath);
  var chartRelTarget = resolveRelTarget_(slideRelsXml, "chart");
  if (!chartRelTarget) throw new Error("Could not find chart relationship in slide rels");
  var chartPath = joinRelPath_(slidePath, chartRelTarget);

  var complete = data.progress;
  var remaining = 100 - complete;
  var chartXml = getText_(pkg, chartPath);
  var newChartXml = chartXml.replace(
    /(<c:numCache>[\s\S]*?<c:pt idx="0"><c:v>)[^<]*(<\/c:v><\/c:pt><c:pt idx="1"><c:v>)[^<]*(<\/c:v>)/,
    "$1" + complete + "$2" + remaining + "$3"
  );
  setText_(pkg, chartPath, newChartXml);

  var chartRelsPath = chartPath.replace(/ppt\/charts\/(chart\d+\.xml)/, "ppt/charts/_rels/$1.rels");
  if (pkg.map[chartRelsPath]) {
    var chartRelsXml = getText_(pkg, chartRelsPath);
    var embedRelTarget = resolveRelTarget_(chartRelsXml, "package");
    if (embedRelTarget) {
      var embedPath = joinRelPath_(chartPath, embedRelTarget);
      if (pkg.map[embedPath]) {
        var embedBytes = getBytes_(pkg, embedPath);
        var embedBlob = Utilities.newBlob(embedBytes, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", "embed.xlsx");
        var embedPkg = unzipToMap_(embedBlob);
        var sheetPath = embedPkg.order.filter(function (n) { return /^xl\/worksheets\/sheet1\.xml$/.test(n); })[0];
        if (sheetPath) {
          var sheetXml = getText_(embedPkg, sheetPath);
          var sheetXml2 = sheetXml.replace(/(<c r="B2"[^>]*>)(?:<f>[^<]*<\/f>)?<v>[^<]*(<\/v>)/, "$1<v>" + complete + "$2");
          sheetXml2 = sheetXml2.replace(/(<c r="B3"[^>]*>)(?:<f>[^<]*<\/f>)?<v>[^<]*(<\/v>)/, "$1<v>" + remaining + "$2");
          setText_(embedPkg, sheetPath, sheetXml2);
          var newEmbedBlob = rezip_(embedPkg);
          setBytes_(pkg, embedPath, newEmbedBlob.getBytes(), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
        }
      }
    }
  }

  var newPptxBlob = rezip_(pkg);
  var uploadResult = graphUploadContent_(loc.driveId, loc.itemId, newPptxBlob);

  return { ok: true, url: shareUrl, webUrl: loc.webUrl, fileName: uploadResult.name };
}

function doGet(e) {
  try {
    var action = e.parameter.action || "list";
    if (action === "authorize") {
      var service = getMicrosoftService_();
      if (service.hasAccess()) {
        return HtmlService.createHtmlOutput("<p>Already authorized with Microsoft Graph — nothing to do.</p>");
      }
      var authorizationUrl = service.getAuthorizationUrl();
      return HtmlService.createHtmlOutput(
        '<p><a href="' + authorizationUrl + '" target="_blank">Click here to authorize the Bupa PMO slide worker to access your OneDrive</a></p>'
      );
    }
    if (action === "list") {
      var sheet = e.parameter.sheet;
      if (sheet === "all") {
        var out = {};
        Object.keys(SHEETS).forEach(function (name) {
          out[name] = readAll_(name).rows;
        });
        return jsonOut_({ ok: true, data: out });
      }
      if (!SHEETS[sheet]) throw new Error("Unknown sheet");
      return jsonOut_({ ok: true, data: readAll_(sheet).rows });
    }
    throw new Error("Unknown action");
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err && err.message ? err.message : err) });
  }
}

function doPost(e) {
  try {
    var body = JSON.parse(e.postData.contents);
    var action = body.action;

    if (action === "generateSlideNow") {
      var key = body.projectKey;
      if (!key) throw new Error("projectKey is required");
      try {
        var result = generateSlideForProject_(key);
        sendNtfy_(key + " status slide regenerated and updated in OneDrive.", "Bupa PMO — slide ready");
        return jsonOut_(result);
      } catch (genErr) {
        var msg = String(genErr && genErr.message ? genErr.message : genErr);
        sendNtfy_(key + " slide generation failed: " + msg, "Bupa PMO — slide failed");
        return jsonOut_({ ok: false, error: msg });
      }
    }

    var sheet = body.sheet;
    if (!SHEETS[sheet]) throw new Error("Unknown sheet: " + sheet);
    var cfg = SHEETS[sheet];

    if (action === "create") {
      var fields = body.fields || {};
      if (sheet !== "Portfolio") fields["Project Key"] = body.projectKey || fields["Project Key"];
      if (sheet === "Portfolio" && !fields["Last Updated"]) {
        fields["Last Updated"] = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");
      }
      if (sheet === "Slide Requests") {
        if (!fields["Requested At"]) {
          fields["Requested At"] = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm");
        }
        if (!fields["Status"]) fields["Status"] = "Pending";
      }
      var id = createRow_(sheet, fields);
      return jsonOut_({ ok: true, id: id });
    }

    if (action === "update") {
      var id2 = body.id;
      var fields2 = body.fields || {};
      if (sheet === "Portfolio") {
        fields2["Last Updated"] = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");
      }
      updateRow_(sheet, id2, fields2);
      return jsonOut_({ ok: true });
    }

    if (action === "delete") {
      if (sheet === "Portfolio" && body.cascade) {
        deleteProjectCascade_(body.id);
      } else {
        deleteRow_(sheet, body.id);
      }
      return jsonOut_({ ok: true });
    }

    throw new Error("Unknown action: " + action);
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err && err.message ? err.message : err) });
  }
}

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
  "Weekly Activities": { idCol: "Row ID", prefix: "WK-", numericId: false },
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
  deleteAllForProject_("Weekly Activities", key);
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

function doGet(e) {
  try {
    var action = e.parameter.action || "list";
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

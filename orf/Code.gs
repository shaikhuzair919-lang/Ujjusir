/**
 * Urdu ORF Teacher Server & Dashboard (Google Apps Script)
 * Fixes:
 * 1. Dashboard audio player via google.script.run + Blob URL (fixes Google Drive hotlink block)
 * 2. Strict duplicate entry prevention (LockService + ResultId match + 60s fingerprint dedup)
 * 3. Attach-recording updates the SAME row instead of creating a duplicate row
 * 4. Truthful accuracy handling (no fake 100%, supports "—" audio-only records)
 * 5. Preserves key=uzair123, ON/OFF + timeLimit settings (JSONP), CSV/Excel export, delete
 */

var ADMIN_KEY = "uzair123";
var AUDIO_FOLDER_NAME = "Urdu_ORF_Recordings";
var HEADERS = [
  "Tareekh", "Naam", "Class", "Sabak", "Accuracy %", "WCPM",
  "Sahi Alfaaz", "Kul Alfaaz", "Galat Alfaaz", "Stars",
  "Recording", "ResultId", "Mode"
];

/* Run this once in Apps Script editor to grant Drive + Spreadsheet permissions */
function authorizeDrive() {
  getAudioFolder_();
  getSheet_();
  return "Authorized OK";
}

function getSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName("ORF Results") || ss.getSheets()[0];
  ensureHeaders_(sh);
  return sh;
}

function ensureHeaders_(sh) {
  if (sh.getLastRow() === 0) {
    sh.appendRow(HEADERS);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight("bold");
    return;
  }
  var lastCol = Math.max(sh.getLastColumn(), 1);
  var existing = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(function(v) {
    return String(v || "").trim();
  });
  var missing = [];
  for (var i = 0; i < HEADERS.length; i++) {
    if (existing.indexOf(HEADERS[i]) === -1) missing.push(HEADERS[i]);
  }
  if (missing.length) {
    sh.getRange(1, lastCol + 1, 1, missing.length).setValues([missing]).setFontWeight("bold");
  }
}

function getColMap_(sh) {
  var lastCol = Math.max(sh.getLastColumn(), 1);
  var hdrs = sh.getRange(1, 1, 1, lastCol).getValues()[0];
  var map = {};
  for (var i = 0; i < hdrs.length; i++) {
    var k = String(hdrs[i] || "").trim();
    if (k && map[k] === undefined) map[k] = i;
  }
  return { map: map, count: lastCol, headers: hdrs };
}

function getAudioFolder_() {
  var it = DriveApp.getFoldersByName(AUDIO_FOLDER_NAME);
  if (it.hasNext()) return it.next();
  return DriveApp.createFolder(AUDIO_FOLDER_NAME);
}

function getSettings_() {
  var props = PropertiesService.getScriptProperties();
  var enabled = props.getProperty("ORF_ENABLED");
  var tl = parseInt(props.getProperty("ORF_TIME_LIMIT"), 10);
  if (isNaN(tl)) tl = 60;
  var on = enabled !== "off";
  return {
    enabled: on,
    open: on,
    timeLimit: Math.max(0, Math.min(600, tl))
  };
}

function saveSettings_(enabled, timeLimit) {
  var props = PropertiesService.getScriptProperties();
  var on = enabled !== false && enabled !== "off" && enabled !== "0" && enabled !== 0;
  var tl = parseInt(timeLimit, 10);
  if (isNaN(tl)) tl = 60;
  tl = Math.max(0, Math.min(600, tl));
  props.setProperty("ORF_ENABLED", on ? "on" : "off");
  props.setProperty("ORF_TIME_LIMIT", String(tl));
  return { enabled: on, timeLimit: tl };
}

function inferMime_(name, fallback) {
  var n = String(name || "").toLowerCase();
  if (n.indexOf(".m4a") >= 0 || n.indexOf(".mp4") >= 0) return "audio/mp4";
  if (n.indexOf(".ogg") >= 0 || n.indexOf(".oga") >= 0) return "audio/ogg";
  if (n.indexOf(".mp3") >= 0) return "audio/mpeg";
  if (n.indexOf(".wav") >= 0) return "audio/wav";
  if (n.indexOf(".webm") >= 0) return "audio/webm";
  var fb = String(fallback || "").split(";")[0].trim();
  if (fb && fb.indexOf("audio/") === 0) return fb;
  return "audio/webm";
}

function extractFileId_(ref) {
  var s = String(ref || "").trim();
  if (!s) return "";
  var m = s.match(/\/d\/([a-zA-Z0-9_-]{10,})/) || s.match(/[?&]id=([a-zA-Z0-9_-]{10,})/);
  if (m) return m[1];
  if (/^[a-zA-Z0-9_-]{15,}$/.test(s)) return s;
  return "";
}

function saveAudioBlob_(data) {
  if (!data || !data.audioBase64) return "";
  try {
    var b64 = String(data.audioBase64);
    if (b64.indexOf(",") >= 0) b64 = b64.split(",").pop();
    if (!b64 || b64.length < 100) return "";
    var bytes = Utilities.base64Decode(b64);
    var ext = String(data.audioExt || "webm").replace(/[^a-z0-9]/gi, "") || "webm";
    var mime = inferMime_("." + ext, data.audioMime);
    var safeName = String(data.name || "student").replace(/[\\/:*?"<>|]+/g, "_").slice(0, 40);
    var stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || "Asia/Kolkata", "yyyyMMdd_HHmmss");
    var fileName = "ORF_" + safeName + "_C" + (data.cls || "") + "_" + stamp + "." + ext;
    var blob = Utilities.newBlob(bytes, mime, fileName);
    var file = getAudioFolder_().createFile(blob);
    try {
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    } catch (shareErr) {}
    return "https://drive.google.com/file/d/" + file.getId() + "/view";
  } catch (err) {
    return "";
  }
}

function jsonOut_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/* ================= POST: Save Result / Attach Recording ================= */
function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    var raw = (e && e.postData && e.postData.contents) ? e.postData.contents : "{}";
    var data = JSON.parse(raw);

    var sh = getSheet_();
    var cm = getColMap_(sh);
    var map = cm.map;
    var totalCols = cm.count;

    var rid = String(data.resultId || "").trim();
    var name = String(data.name || "").trim();
    var cls = String(data.cls || "").trim();
    var passage = String(data.passage || "").trim();
    var correct = Number(data.correct || 0);
    var total = Number(data.total || data.attempted || 0);
    var mode = String(data.mode || "").trim();
    var isAudioOnly = (data.acc === "" || data.acc === null || data.acc === undefined);
    var acc = isAudioOnly ? "—" : Number(data.acc);
    if (!isAudioOnly) {
      if (isNaN(acc)) acc = 0;
      if (total > 0 && correct < total && acc >= 100) acc = 99;
      if (correct <= 0) acc = 0;
    }
    var wcpm = (data.wcpm === "" || data.wcpm === null || data.wcpm === undefined) ? "—" : Number(data.wcpm || 0);
    var wrong = String(data.wrong || "").trim();
    var stars = isAudioOnly ? 0 : Number(data.stars || 0);

    var lastRow = sh.getLastRow();
    var rows = lastRow > 1 ? sh.getRange(2, 1, lastRow - 1, totalCols).getValues() : [];

    var colRid = map["ResultId"];
    var colRec = map["Recording"];
    var colDate = map["Tareekh"];
    var colName = map["Naam"];
    var colCls = map["Class"];
    var colSabak = map["Sabak"];
    var colAcc = map["Accuracy %"];
    var colSahi = map["Sahi Alfaaz"];
    var colKul = map["Kul Alfaaz"];

    /* Layer 1: Exact ResultId match -> NEVER duplicate; attach recording if provided */
    if (rid && colRid !== undefined) {
      for (var i = rows.length - 1; i >= 0; i--) {
        if (String(rows[i][colRid] || "").trim() === rid) {
          var sheetRow = i + 2;
          if (data.audioBase64) {
            var existingRec = colRec !== undefined ? String(rows[i][colRec] || "").trim() : "";
            if (!existingRec || data.attachRecording) {
              var newUrl = saveAudioBlob_(data);
              if (newUrl && colRec !== undefined) {
                sh.getRange(sheetRow, colRec + 1).setValue(newUrl);
                return jsonOut_({ ok: true, updated: true, recording: newUrl });
              }
            }
          }
          return jsonOut_({ ok: true, duplicate: true });
        }
      }
    }

    /* Layer 2: 60-second fingerprint dedup (guards against double submit without matching rid) */
    var nowMs = Date.now();
    var checkFrom = Math.max(0, rows.length - 10);
    for (var j = rows.length - 1; j >= checkFrom; j--) {
      var r = rows[j];
      var rowTime = (colDate !== undefined && r[colDate] instanceof Date) ? r[colDate].getTime() : 0;
      var recent = rowTime ? Math.abs(nowMs - rowTime) <= 60000 : false;
      if (recent &&
          String(r[colName] || "").trim() === name &&
          String(r[colCls] || "").trim() === cls &&
          String(r[colSabak] || "").trim() === passage &&
          String(r[colSahi]) === String(correct) &&
          String(r[colKul]) === String(total) &&
          String(r[colAcc]) === String(acc)) {
        var dupRow = j + 2;
        if (data.audioBase64 && colRec !== undefined && !String(r[colRec] || "").trim()) {
          var recUrl2 = saveAudioBlob_(data);
          if (recUrl2) {
            sh.getRange(dupRow, colRec + 1).setValue(recUrl2);
            if (rid && colRid !== undefined && !String(r[colRid] || "").trim()) {
              sh.getRange(dupRow, colRid + 1).setValue(rid);
            }
            return jsonOut_({ ok: true, updated: true, recording: recUrl2 });
          }
        }
        return jsonOut_({ ok: true, duplicate: true });
      }
    }

    /* New unique entry */
    var recUrl = saveAudioBlob_(data);
    var outRow = new Array(totalCols);
    for (var c = 0; c < totalCols; c++) outRow[c] = "";
    if (map["Tareekh"] !== undefined) outRow[map["Tareekh"]] = new Date();
    if (map["Naam"] !== undefined) outRow[map["Naam"]] = name;
    if (map["Class"] !== undefined) outRow[map["Class"]] = cls;
    if (map["Sabak"] !== undefined) outRow[map["Sabak"]] = passage;
    if (map["Accuracy %"] !== undefined) outRow[map["Accuracy %"]] = acc;
    if (map["WCPM"] !== undefined) outRow[map["WCPM"]] = wcpm;
    if (map["Sahi Alfaaz"] !== undefined) outRow[map["Sahi Alfaaz"]] = correct;
    if (map["Kul Alfaaz"] !== undefined) outRow[map["Kul Alfaaz"]] = total;
    if (map["Galat Alfaaz"] !== undefined) outRow[map["Galat Alfaaz"]] = wrong;
    if (map["Stars"] !== undefined) outRow[map["Stars"]] = stars;
    if (map["Recording"] !== undefined) outRow[map["Recording"]] = recUrl;
    if (map["ResultId"] !== undefined) outRow[map["ResultId"]] = rid;
    if (map["Mode"] !== undefined) outRow[map["Mode"]] = mode;

    sh.appendRow(outRow);
    return jsonOut_({ ok: true, created: true, recording: recUrl });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
}

/* ================= RPC for Dashboard: Audio Player, Settings, Delete ================= */
function getRecordingAudio(key, fileRef) {
  if (String(key || "") !== ADMIN_KEY) {
    return { ok: false, error: "Unauthorized" };
  }
  try {
    var fileId = extractFileId_(fileRef);
    if (!fileId) return { ok: false, error: "Invalid recording link" };
    var file = DriveApp.getFileById(fileId);
    var blob = file.getBlob();
    var mime = inferMime_(file.getName(), blob.getContentType());
    var b64 = Utilities.base64Encode(blob.getBytes());
    return { ok: true, mime: mime, base64: b64, name: file.getName() };
  } catch (err) {
    return { ok: false, error: String(err) };
  }
}

function saveSettingsRpc(key, enabled, timeLimit) {
  if (String(key || "") !== ADMIN_KEY) return { ok: false, error: "Unauthorized" };
  var st = saveSettings_(enabled, timeLimit);
  return { ok: true, settings: st };
}

function deleteRecordRpc(key, rid, rowNum) {
  if (String(key || "") !== ADMIN_KEY) return { ok: false, error: "Unauthorized" };
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var sh = getSheet_();
    var cm = getColMap_(sh);
    var targetRow = -1;
    var ridStr = String(rid || "").trim();
    if (ridStr && cm.map["ResultId"] !== undefined && sh.getLastRow() > 1) {
      var vals = sh.getRange(2, cm.map["ResultId"] + 1, sh.getLastRow() - 1, 1).getValues();
      for (var i = vals.length - 1; i >= 0; i--) {
        if (String(vals[i][0] || "").trim() === ridStr) { targetRow = i + 2; break; }
      }
    }
    if (targetRow < 2) {
      var r = parseInt(rowNum, 10);
      if (!isNaN(r) && r >= 2 && r <= sh.getLastRow()) targetRow = r;
    }
    if (targetRow < 2) return { ok: false, error: "Row not found" };
    if (cm.map["Recording"] !== undefined) {
      var ref = sh.getRange(targetRow, cm.map["Recording"] + 1).getValue();
      var fid = extractFileId_(ref);
      if (fid) { try { DriveApp.getFileById(fid).setTrashed(true); } catch (e) {} }
    }
    sh.deleteRow(targetRow);
    return { ok: true };
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
}

function deleteAllRpc(key) {
  if (String(key || "") !== ADMIN_KEY) return { ok: false, error: "Unauthorized" };
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var sh = getSheet_();
    var last = sh.getLastRow();
    if (last > 1) {
      var cm = getColMap_(sh);
      if (cm.map["Recording"] !== undefined) {
        var vals = sh.getRange(2, cm.map["Recording"] + 1, last - 1, 1).getValues();
        for (var i = 0; i < vals.length; i++) {
          var fid = extractFileId_(vals[i][0]);
          if (fid) { try { DriveApp.getFileById(fid).setTrashed(true); } catch (e) {} }
        }
      }
      sh.deleteRows(2, last - 1);
    }
    return { ok: true };
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
}

/* ================= GET: Settings JSONP & Teacher Dashboard ================= */
function doGet(e) {
  var p = (e && e.parameter) ? e.parameter : {};

  /* Public settings JSONP for the student web app */
  if (p.action === "settings") {
    var st = getSettings_();
    var cb = String(p.callback || "").replace(/[^a-zA-Z0-9_$.]/g, "");
    var payload = JSON.stringify(st);
    if (cb) {
      return ContentService.createTextOutput(cb + "(" + payload + ");")
        .setMimeType(ContentService.MimeType.JAVASCRIPT);
    }
    return jsonOut_(st);
  }

  /* Teacher dashboard auth */
  if (String(p.key || "") !== ADMIN_KEY) {
    return HtmlService.createHtmlOutput(
      '<meta name="viewport" content="width=device-width,initial-scale=1">' +
      '<div style="font-family:sans-serif;padding:32px;text-align:center">' +
      '<h2>ORF Teacher Dashboard</h2><p>Ghalat ya khali key.</p></div>'
    ).setTitle("ORF Teacher Dashboard");
  }

  var notice = "";
  if (p.action === "savesettings") {
    var saved = saveSettings_(p.enabled, p.time);
    notice = "Settings save ho gayi: Test " + (saved.enabled ? "ON" : "OFF") +
      ", Time: " + (saved.timeLimit ? saved.timeLimit + "s" : "Bina time");
  }
  if (p.del === "all") {
    deleteAllRpc(ADMIN_KEY);
    notice = "Saare records delete ho gaye.";
  } else if (p.del) {
    var delRes = deleteRecordRpc(ADMIN_KEY, "", p.del);
    if (delRes.ok) notice = "Record delete ho gaya.";
  }

  return renderDashboard_(notice);
}

function esc_(s) {
  return String(s == null ? "" : s)
    .replace(/&/g, "&amp;").replace(/</g, "&lt;")
    .replace(/>/g, "&gt;").replace(/"/g, "&quot;").replace(/'/g, "&#39;");
}

function csvCell_(v) {
  return '"' + String(v == null ? "" : v).replace(/"/g, '""') + '"';
}

function renderDashboard_(notice) {
  var sh = getSheet_();
  var cm = getColMap_(sh);
  var map = cm.map;
  var st = getSettings_();
  var tz = Session.getScriptTimeZone() || "Asia/Kolkata";
  var lastRow = sh.getLastRow();
  var rawRows = lastRow > 1 ? sh.getRange(2, 1, lastRow - 1, cm.count).getValues() : [];

  var records = [];
  for (var i = 0; i < rawRows.length; i++) {
    var r = rawRows[i];
    var dt = map["Tareekh"] !== undefined ? r[map["Tareekh"]] : "";
    var dtStr = (dt instanceof Date) ? Utilities.formatDate(dt, tz, "dd/MM/yyyy hh:mm a") : String(dt || "");
    var recLink = map["Recording"] !== undefined ? String(r[map["Recording"]] || "").trim() : "";
    records.push({
      rowNum: i + 2,
      date: dtStr,
      name: map["Naam"] !== undefined ? String(r[map["Naam"]] || "") : "",
      cls: map["Class"] !== undefined ? String(r[map["Class"]] || "") : "",
      sabak: map["Sabak"] !== undefined ? String(r[map["Sabak"]] || "") : "",
      acc: map["Accuracy %"] !== undefined ? r[map["Accuracy %"]] : "",
      wcpm: map["WCPM"] !== undefined ? r[map["WCPM"]] : "",
      sahi: map["Sahi Alfaaz"] !== undefined ? r[map["Sahi Alfaaz"]] : "",
      kul: map["Kul Alfaaz"] !== undefined ? r[map["Kul Alfaaz"]] : "",
      galat: map["Galat Alfaaz"] !== undefined ? String(r[map["Galat Alfaaz"]] || "") : "",
      stars: map["Stars"] !== undefined ? r[map["Stars"]] : "",
      rec: recLink,
      fileId: extractFileId_(recLink),
      rid: map["ResultId"] !== undefined ? String(r[map["ResultId"]] || "") : "",
      mode: map["Mode"] !== undefined ? String(r[map["Mode"]] || "") : ""
    });
  }

  /* Build CSV + XLS export strings */
  var csvLines = ["\uFEFF" + HEADERS.map(csvCell_).join(",")];
  var xlsRows = ['<tr>' + HEADERS.map(function(h) { return '<th>' + esc_(h) + '</th>'; }).join('') + '</tr>'];
  for (var k = 0; k < records.length; k++) {
    var x = records[k];
    var vals = [x.date, x.name, x.cls, x.sabak, x.acc, x.wcpm, x.sahi, x.kul, x.galat, x.stars, x.rec, x.rid, x.mode];
    csvLines.push(vals.map(csvCell_).join(","));
    xlsRows.push('<tr>' + vals.map(function(v) { return '<td>' + esc_(v) + '</td>'; }).join('') + '</tr>');
  }
  var expObj = {
    csv: csvLines.join("\r\n"),
    xls: '<html xmlns:x="urn:schemas-microsoft-com:office:excel"><head><meta charset="UTF-8"></head><body><table border="1">' +
      xlsRows.join("") + '</table></body></html>'
  };

  /* Build cards (newest first) */
  var cardsHtml = "";
  if (!records.length) {
    cardsHtml = '<div class="card" style="text-align:center;padding:24px">Abhi koi result nahi aaya.</div>';
  } else {
    for (var m = records.length - 1; m >= 0; m--) {
      var rec = records[m];
      var accNum = Number(rec.acc);
      var isAccNum = rec.acc !== "" && rec.acc !== "—" && !isNaN(accNum);
      var accColor = !isAccNum ? "#555" : (accNum >= 85 ? "#178a4c" : (accNum >= 60 ? "#c77800" : "#b3261e"));
      var accText = isAccNum ? (accNum + "%") : "—";
      var starCount = Number(rec.stars) || 0;
      var starHtml = starCount > 0 ? ("⭐".repeat(Math.min(3, starCount))) : "";
      var recHtml = "";
      if (rec.fileId) {
        recHtml =
          '<div class="crec" id="rec-' + rec.rowNum + '">' +
          '<div class="recrow">' +
          '<button type="button" class="playbtn" onclick="playRec(' + rec.rowNum + ',\'' + esc_(rec.fileId) + '\',this)">▶ ریکارڈنگ سنیں (Play)</button>' +
          '<a class="dlink" href="' + esc_(rec.rec) + '" target="_blank" rel="noopener">↗ Drive</a>' +
          '</div>' +
          '<audio id="aud-' + rec.rowNum + '" controls preload="none" style="display:none;width:100%;margin-top:8px"></audio>' +
          '<div class="recmsg" id="rmsg-' + rec.rowNum + '"></div>' +
          '</div>';
      } else {
        recHtml = '<div class="crec muted">🎙 Is entry mein recording nahi hai</div>';
      }

      cardsHtml +=
        '<div class="card" id="card-' + rec.rowNum + '" data-search="' + esc_((rec.name + " " + rec.sabak + " " + rec.cls).toLowerCase()) + '">' +
        '<div class="chead">' +
        '<div><div class="cname">' + esc_(rec.name) + (starHtml ? ' <span style="font-size:15px">' + starHtml + '</span>' : '') + '</div>' +
        '<div class="cmeta">Class ' + esc_(rec.cls) + ' • ' + esc_(rec.sabak) +
        (rec.mode ? ' • <span class="badge">' + esc_(rec.mode) + '</span>' : '') +
        '<br>' + esc_(rec.date) + '</div></div>' +
        '<div class="cacc" style="color:' + accColor + '">' + esc_(accText) + '</div>' +
        '</div>' +
        '<div class="cgrid">' +
        '<div><span>Sahi / Kul</span><b>' + esc_(rec.sahi) + ' / ' + esc_(rec.kul) + '</b></div>' +
        '<div><span>WCPM</span><b>' + esc_(rec.wcpm === "" ? "—" : rec.wcpm) + '</b></div>' +
        '</div>' +
        (rec.galat ? '<div class="cwrong"><b>Galat:</b> ' + esc_(rec.galat) + '</div>' : '') +
        recHtml +
        '<div class="cfoot"><button type="button" class="delbtn" onclick="delOne(' + rec.rowNum + ',\'' + esc_(rec.rid) + '\',this)">🗑 Delete</button></div>' +
        '</div>';
    }
  }

  var html =
    '<meta name="viewport" content="width=device-width,initial-scale=1">' +
    '<title>ORF Teacher Dashboard</title>' +
    '<style>' +
    '*{box-sizing:border-box}body{font-family:system-ui,-apple-system,sans-serif;margin:0;background:#eef5f1;color:#12312a}' +
    'h2{background:#0b6e4f;color:#fff;margin:0;padding:16px;font-size:20px;display:flex;justify-content:space-between;align-items:center}' +
    '.wrap{padding:12px;max-width:720px;margin:0 auto}' +
    '.box{background:#fff;border:1px solid #cfe0d8;border-radius:14px;padding:14px;margin:0 0 12px}' +
    '.settings{display:flex;gap:12px;flex-wrap:wrap;align-items:end}' +
    '.settings label{font-weight:700;font-size:14px}' +
    '.settings select,.settings input{font-size:16px;padding:8px;border:1px solid #bdd4c9;border-radius:8px;margin-top:4px}' +
    '.bar{display:flex;gap:8px;flex-wrap:wrap;margin:0 0 12px}' +
    '.btn{color:#fff;text-decoration:none;font-weight:700;padding:10px 14px;border-radius:10px;border:none;cursor:pointer;font-size:14px}' +
    '.msg{background:#e6f4ea;border:1px solid #0b6e4f;color:#0b6e4f;padding:10px 12px;border-radius:10px;font-weight:700;margin:0 0 12px}' +
    '.search{width:100%;padding:10px 14px;border:1px solid #bdd4c9;border-radius:10px;font-size:15px;margin:0 0 12px}' +
    '.card{background:#fff;border:1px solid #d4e3dc;border-radius:14px;padding:14px;margin:0 0 12px;box-shadow:0 2px 8px rgba(0,0,0,.04)}' +
    '.chead{display:flex;justify-content:space-between;gap:10px;align-items:flex-start}' +
    '.cname{font-size:19px;font-weight:700}.cacc{font-size:24px;font-weight:800;white-space:nowrap}' +
    '.cmeta{color:#556b63;font-size:13.5px;margin:4px 0 10px;line-height:1.5}' +
    '.badge{background:#e6f2ec;color:#0b6e4f;padding:2px 8px;border-radius:99px;font-size:12px;font-weight:700}' +
    '.cgrid{display:flex;gap:10px}.cgrid div{flex:1;background:#f0f7f4;border-radius:10px;padding:8px;text-align:center}' +
    '.cgrid span{font-size:12px;color:#556b63}.cgrid b{display:block;font-size:18px;margin-top:2px}' +
    '.cwrong{margin-top:10px;background:#fdecea;color:#8c1d18;padding:8px 10px;border-radius:10px;font-size:14px}' +
    '.crec{margin-top:10px;padding-top:10px;border-top:1px dashed #d4e3dc}' +
    '.crec.muted{color:#6d7f78;font-size:13px}' +
    '.recrow{display:flex;gap:8px;align-items:center;flex-wrap:wrap}' +
    '.playbtn{background:#0b6e4f;color:#fff;border:none;border-radius:10px;padding:9px 14px;font-weight:700;font-size:14px;cursor:pointer}' +
    '.playbtn:disabled{opacity:.6;cursor:wait}' +
    '.dlink{color:#1565c0;font-weight:700;font-size:13px;text-decoration:none;padding:6px 10px;background:#e8f0fe;border-radius:8px}' +
    '.recmsg{font-size:13px;color:#b3261e;margin-top:6px}' +
    '.cfoot{margin-top:10px;text-align:right}' +
    '.delbtn{background:none;border:1px solid #f0b7b4;color:#b3261e;border-radius:8px;padding:5px 10px;font-size:12.5px;font-weight:700;cursor:pointer}' +
    '</style>' +
    '<h2><span>Urdu ORF Results (<span id="resCount">' + records.length + '</span>)</span></h2>' +
    '<div class="wrap">' +
    '<div id="noticeBox" class="msg" style="' + (notice ? '' : 'display:none') + '">' + esc_(notice) + '</div>' +
    '<div class="box settings">' +
    '<label>Website / Test<br><select id="setEnabled">' +
    '<option value="on"' + (st.enabled ? ' selected' : '') + '>ON</option>' +
    '<option value="off"' + (!st.enabled ? ' selected' : '') + '>OFF</option>' +
    '</select></label>' +
    '<label>Test ka time (second)<br><input type="number" id="setTime" min="0" max="600" step="5" value="' + st.timeLimit + '" style="width:110px"></label>' +
    '<span style="color:#555;font-size:13px">0 = bina time ke</span>' +
    '<button type="button" class="btn" style="background:#0b6e4f" id="saveSetBtn" onclick="saveSet()">Settings save karo</button>' +
    '</div>' +
    '<div class="bar">' +
    '<button type="button" class="btn" style="background:#1565c0" onclick="dlExport(\'csv\')">CSV download</button>' +
    '<button type="button" class="btn" style="background:#2e7d32" onclick="dlExport(\'xls\')">Excel download</button>' +
    '<button type="button" class="btn" style="background:#b3261e" onclick="delAll()">Saare records delete karo</button>' +
    '</div>' +
    '<input type="search" class="search" id="searchBox" placeholder="Naam, class ya sabak talash karein..." oninput="filterCards(this.value)">' +
    '<div id="cardsList">' + cardsHtml + '</div>' +
    '</div>' +
    '<script>' +
    'var KEY=' + JSON.stringify(ADMIN_KEY) + ';' +
    'var EXP=' + JSON.stringify(expObj).replace(/</g, "\\u003c") + ';' +
    'var audioCache={};' +
    'function showNotice(txt){var n=document.getElementById("noticeBox");n.textContent=txt;n.style.display="block";}' +
    'function b64ToBlobUrl(b64,mime){' +
    '  var bin=atob(b64),len=bin.length,u8=new Uint8Array(len);' +
    '  for(var i=0;i<len;i++)u8[i]=bin.charCodeAt(i);' +
    '  return URL.createObjectURL(new Blob([u8],{type:mime||"audio/webm"}));' +
    '}' +
    'function playRec(rowNum,fileId,btn){' +
    '  var aud=document.getElementById("aud-"+rowNum);' +
    '  var msg=document.getElementById("rmsg-"+rowNum);' +
    '  msg.textContent="";' +
    '  if(audioCache[fileId]){' +
    '    aud.src=audioCache[fileId];aud.style.display="block";aud.play().catch(function(){});return;' +
    '  }' +
    '  btn.disabled=true;btn.textContent="⏳ Load ho raha hai...";' +
    '  google.script.run' +
    '    .withSuccessHandler(function(res){' +
    '      btn.disabled=false;btn.textContent="▶ ریکارڈنگ سنیں (Play)";' +
    '      if(!res||!res.ok||!res.base64){msg.textContent="⚠️ "+(res&&res.error?res.error:"Audio load nahi ho saka");return;}' +
    '      var url=b64ToBlobUrl(res.base64,res.mime);' +
    '      audioCache[fileId]=url;' +
    '      aud.src=url;aud.style.display="block";aud.load();' +
    '      var p=aud.play();' +
    '      if(p&&p.catch){p.catch(function(){msg.textContent="Player khul gaya — ▶ Play dabakar sunein.";});}' +
    '      var row=btn.parentNode;' +
    '      if(!row.querySelector(".dlbtn")){' +
    '        var dl=document.createElement("a");dl.className="dlink dlbtn";dl.href=url;dl.download=res.name||"recording.webm";dl.textContent="⬇ Download";row.appendChild(dl);' +
    '      }' +
    '    })' +
    '    .withFailureHandler(function(err){' +
    '      btn.disabled=false;btn.textContent="▶ ریکارڈنگ سنیں (Play)";' +
    '      msg.textContent="⚠️ Server error: "+(err&&err.message?err.message:err);' +
    '    })' +
    '    .getRecordingAudio(KEY,fileId);' +
    '}' +
    'function saveSet(){' +
    '  var btn=document.getElementById("saveSetBtn");' +
    '  btn.disabled=true;btn.textContent="Saving...";' +
    '  var en=document.getElementById("setEnabled").value;' +
    '  var tl=document.getElementById("setTime").value;' +
    '  google.script.run' +
    '    .withSuccessHandler(function(res){' +
    '      btn.disabled=false;btn.textContent="Settings save karo";' +
    '      if(res&&res.ok)showNotice("✓ Settings save ho gayi: Test "+(res.settings.enabled?"ON":"OFF")+", Time: "+(res.settings.timeLimit?res.settings.timeLimit+"s":"Bina time"));' +
    '    })' +
    '    .withFailureHandler(function(){btn.disabled=false;btn.textContent="Settings save karo";showNotice("⚠️ Settings save nahi ho saki");})' +
    '    .saveSettingsRpc(KEY,en,tl);' +
    '}' +
    'function delOne(rowNum,rid,btn){' +
    '  if(!confirm("Ye record delete karein?"))return;' +
    '  btn.disabled=true;btn.textContent="Deleting...";' +
    '  google.script.run' +
    '    .withSuccessHandler(function(res){' +
    '      if(res&&res.ok){var c=document.getElementById("card-"+rowNum);if(c)c.remove();' +
    '        var cnt=document.getElementById("resCount");cnt.textContent=Math.max(0,(parseInt(cnt.textContent,10)||1)-1);' +
    '        showNotice("✓ Record delete ho gaya.");}' +
    '      else{btn.disabled=false;btn.textContent="🗑 Delete";}' +
    '    })' +
    '    .withFailureHandler(function(){btn.disabled=false;btn.textContent="🗑 Delete";})' +
    '    .deleteRecordRpc(KEY,rid,rowNum);' +
    '}' +
    'function delAll(){' +
    '  if(!confirm("Saare records aur recordings delete karein?"))return;' +
    '  google.script.run' +
    '    .withSuccessHandler(function(res){' +
    '      if(res&&res.ok){document.getElementById("cardsList").innerHTML="<div class=card style=text-align:center;padding:24px>Abhi koi result nahi aaya.</div>";' +
    '        document.getElementById("resCount").textContent="0";showNotice("✓ Saare records delete ho gaye.");}' +
    '    })' +
    '    .deleteAllRpc(KEY);' +
    '}' +
    'function filterCards(q){' +
    '  q=String(q||"").trim().toLowerCase();' +
    '  var cs=document.querySelectorAll("#cardsList .card[data-search]");' +
    '  for(var i=0;i<cs.length;i++)cs[i].style.display=(!q||cs[i].dataset.search.indexOf(q)>=0)?"":"none";' +
    '}' +
    'function dlExport(k){' +
    '  var mime=k==="csv"?"text/csv;charset=utf-8":"application/vnd.ms-excel;charset=utf-8";' +
    '  var b=new Blob([EXP[k]],{type:mime});' +
    '  var a=document.createElement("a");a.href=URL.createObjectURL(b);a.download="orf-results."+k;' +
    '  document.body.appendChild(a);a.click();a.remove();' +
    '}' +
    '</script>';

  return HtmlService.createHtmlOutput(html)
    .setTitle("ORF Teacher Dashboard")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

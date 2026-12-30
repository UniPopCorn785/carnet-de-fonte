/**
 * Carnet de fonte — Pont de synchronisation Google Sheets
 * À coller dans Extensions -> Apps Script de ton Google Sheet « Carnet de fonte ».
 * Déployer -> Nouveau déploiement -> Application Web :
 *   - Exécuter en tant que : Moi
 *   - Qui a accès : Tout le monde (sécurisé par le jeton privé dans l'onglet Reglages)
 */

function getApiToken_(ss) {
  const sh = ss.getSheetByName("Reglages");
  if (!sh) return "";
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === "api_token") return String(rows[i][1] || "").trim();
  }
  return "";
}

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function readAll_(ss) {
  // Sessions
  const sessSheet = ss.getSheetByName("Sessions");
  const sessRows = sessSheet ? sessSheet.getDataRange().getValues() : [];
  const sessions = [];
  for (let i = 1; i < sessRows.length; i++) {
    const r = sessRows[i];
    if (!r[0] || !r[1] || !r[2]) continue;
    let ex = [];
    try { ex = JSON.parse(r[10] || "[]"); } catch (e) {}
    sessions.push({
      id: String(r[0]),
      date: formatDateCell_(r[1]),
      day: String(r[2]),
      feeling: r[3] === "" || r[3] == null ? null : Number(r[3]),
      energy: r[4] === "" || r[4] == null ? null : String(r[4]),
      pain: r[5] === "" || r[5] == null ? null : Number(r[5]),
      notes: String(r[6] || ""),
      savedAt: String(r[7] || ""),
      source: String(r[8] || "app"),
      ex: ex
    });
  }

  // Objectifs
  const tgtSheet = ss.getSheetByName("Objectifs");
  const tgtRows = tgtSheet ? tgtSheet.getDataRange().getValues() : [];
  const targets = {};
  for (let i = 1; i < tgtRows.length; i++) {
    const r = tgtRows[i];
    if (!r[0]) continue;
    let ex = {};
    try { ex = JSON.parse(r[3] || "{}"); } catch (e) {}
    targets[String(r[0])] = {
      updatedAt: formatDateCell_(r[1]),
      note: String(r[2] || ""),
      ex: ex
    };
  }

  // Exercices
  const exSheet = ss.getSheetByName("Exercices");
  const exRows = exSheet ? exSheet.getDataRange().getValues() : [];
  const exercises = [];
  if (exRows.length > 1) {
    const headers = exRows[0].map(String);
    for (let i = 1; i < exRows.length; i++) {
      const r = exRows[i];
      if (!r[0]) continue;
      const item = {};
      for (let c = 0; c < headers.length; c++) item[headers[c]] = r[c];
      exercises.push(item);
    }
  }

  // Reglages
  const regSheet = ss.getSheetByName("Reglages");
  const regRows = regSheet ? regSheet.getDataRange().getValues() : [];
  const settings = {};
  for (let i = 1; i < regRows.length; i++) {
    const k = String(regRows[i][0] || "");
    if (!k || k === "api_token") continue;
    settings[k] = regRows[i][1];
  }

  return { ok: true, sessions: sessions, targets: targets, exercises: exercises, settings: settings };
}

function formatDateCell_(val) {
  if (!val) return "";
  if (val instanceof Date) {
    const y = val.getFullYear();
    const m = String(val.getMonth() + 1).padStart(2, "0");
    const d = String(val.getDate()).padStart(2, "0");
    return y + "-" + m + "-" + d;
  }
  return String(val).slice(0, 10);
}

function formatResume_(exList) {
  if (!Array.isArray(exList)) return "";
  return exList.filter(function(x) { return x.sets && x.sets.length; }).map(function(x) {
    const reps = x.sets.map(function(s) { return s.r; }).join("/");
    if (x.unit === "s") return (x.name || x.key) + ": " + reps + " s";
    if (x.unit === "pdc") return (x.name || x.key) + ": " + reps + " reps";
    const ws = x.sets.map(function(s) { return s.w || 0; });
    const wMax = Math.max.apply(null, ws);
    return (x.name || x.key) + ": " + reps + " @ " + (wMax ? (wMax + " kg") : "PDC");
  }).join(" | ");
}

function upsertRow_(sheet, keyColIndex, keyValue, rowValues) {
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][keyColIndex]) === String(keyValue)) {
      sheet.getRange(i + 1, 1, 1, rowValues.length).setValues([rowValues]);
      return;
    }
  }
  sheet.appendRow(rowValues);
}

function doGet(e) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const expected = getApiToken_(ss);
  const token = (e && e.parameter && e.parameter.token) ? String(e.parameter.token).trim() : "";
  if (!expected || token !== expected) {
    return jsonOut_({ ok: false, error: "unauthorized" });
  }
  return jsonOut_(readAll_(ss));
}

function doPost(e) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const expected = getApiToken_(ss);
  let body = {};
  try { body = JSON.parse((e && e.postData && e.postData.contents) || "{}"); } catch (err) {
    return jsonOut_({ ok: false, error: "invalid_json" });
  }
  if (!expected || String(body.token || "").trim() !== expected) {
    return jsonOut_({ ok: false, error: "unauthorized" });
  }

  const action = String(body.action || "");
  const nowIso = new Date().toISOString();

  if (action === "saveSession" && body.session) {
    const s = body.session;
    const sessSheet = ss.getSheetByName("Sessions");
    const row = [
      String(s.id || (s.date + "-" + s.day)),
      String(s.date || ""),
      String(s.day || ""),
      s.feeling == null ? "" : s.feeling,
      s.energy == null ? "" : s.energy,
      s.pain == null ? "" : s.pain,
      String(s.notes || ""),
      String(s.savedAt || nowIso),
      String(s.source || "app"),
      formatResume_(s.ex || []),
      JSON.stringify(s.ex || [])
    ];
    upsertRow_(sessSheet, 0, row[0], row);

    if (body.targetUpdate && body.targetUpdate.day_id) {
      const t = body.targetUpdate;
      const tgtSheet = ss.getSheetByName("Objectifs");
      upsertRow_(tgtSheet, 0, t.day_id, [
        String(t.day_id),
        String(t.updatedAt || nowIso.slice(0, 10)),
        String(t.note || ""),
        JSON.stringify(t.ex || {})
      ]);
    }
    return jsonOut_({ ok: true, saved: row[0] });
  }

  if (action === "deleteSession" && body.id) {
    const sessSheet = ss.getSheetByName("Sessions");
    const rows = sessSheet.getDataRange().getValues();
    for (let i = rows.length - 1; i >= 1; i--) {
      if (String(rows[i][0]) === String(body.id)) {
        sessSheet.deleteRow(i + 1);
        return jsonOut_({ ok: true, deleted: body.id });
      }
    }
    return jsonOut_({ ok: true, deleted: null });
  }

  if (action === "setSetting" && body.key) {
    const regSheet = ss.getSheetByName("Reglages");
    if (String(body.key) === "api_token") return jsonOut_({ ok: false, error: "forbidden" });
    upsertRow_(regSheet, 0, String(body.key), [String(body.key), body.value, nowIso]);
    return jsonOut_({ ok: true });
  }

  if (action === "saveTarget" && body.day_id && body.target) {
    const tgtSheet = ss.getSheetByName("Objectifs");
    upsertRow_(tgtSheet, 0, String(body.day_id), [
      String(body.day_id),
      String(body.target.updatedAt || nowIso.slice(0, 10)),
      String(body.target.note || ""),
      JSON.stringify(body.target.ex || {})
    ]);
    return jsonOut_({ ok: true });
  }

  return jsonOut_({ ok: false, error: "unknown_action" });
}

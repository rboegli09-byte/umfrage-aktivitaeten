/**
 * Backend für die Umfrage – in Google Apps Script einfügen (siehe README.md).
 * Speichert jede Antwort als Zeile im Tabellenblatt "Antworten".
 */

// >>> HIER EIGENES ADMIN-PASSWORT SETZEN <<<
const ADMIN_PASSWORD = "BITTE_AENDERN";

const SHEET_NAME = "Antworten";
const ACTIVITIES = [
  "Mario Kart", "UNO", "Jassen", "Monopoly", "Fifa", "Flip Seven", "MTG",
  "Super Smash", "Schach", "Stadt-Land-Vollpfosten", "Poker/Blackjack",
  "Phase 10", "Imposter", "Töggelikasten", "Tischtennis"
];
const HEADERS = ["Datum", "Name", "Vorname"].concat(ACTIVITIES, ["Unterschrift"]);

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
  }
  return sh;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// Neue Antwort speichern
function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents);
    const name = String(d.name || "").trim().slice(0, 100);
    const vorname = String(d.vorname || "").trim().slice(0, 100);
    if (!name || !vorname) return json_({ ok: false, error: "Name/Vorname fehlt" });

    const cells = ACTIVITIES.map(a => {
      const x = (d.answers || {})[a] || {};
      return x.dabei ? (x.mitnehmen ? "dabei+mitnehmen" : "dabei") : "";
    });
    const count = cells.filter(Boolean).length;
    if (count < 1 || count > 2) return json_({ ok: false, error: "Bitte 1–2 Aktivitäten wählen" });

    const sig = String(d.signature || "");
    if (!sig.startsWith("data:image/png;base64,") || sig.length > 45000)
      return json_({ ok: false, error: "Unterschrift fehlt oder ist ungültig" });

    // Formel-Injection in Google Sheets/Excel verhindern
    const safe = s => /^[=+\-@]/.test(s) ? "'" + s : s;

    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      sheet_().appendRow([new Date().toISOString(), safe(name), safe(vorname)].concat(cells, [sig]));
    } finally {
      lock.releaseLock();
    }
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}

// Alle Antworten für den Admin-Bereich (nur mit Passwort)
function doGet(e) {
  if (!e.parameter.pw || e.parameter.pw !== ADMIN_PASSWORD || ADMIN_PASSWORD === "BITTE_AENDERN")
    return json_({ ok: false, error: "Falsches Passwort" });
  const values = sheet_().getDataRange().getValues();
  const head = values.shift();
  const rows = values.map(r => {
    const o = {};
    head.forEach((h, i) => {
      o[h] = r[i] instanceof Date ? r[i].toISOString() : String(r[i]).replace(/^'/, "");
    });
    return o;
  });
  return json_({ ok: true, rows: rows });
}

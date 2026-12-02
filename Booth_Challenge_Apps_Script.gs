/**
 * Booth Challenge - Google Sheets central database
 * Supports globally unique player IDs, score submissions and leaderboard reads.
 */
const SPREADSHEET_ID = "102XgGySb12bKNP_KuIbeNpRpoMmCv1SwP_J_q9spVTc";
const SHEET_NAME = "Game Records";
const HEADERS = [
  "Timestamp",
  "Player Number",
  "Player Name",
  "Plane Design",
  "Plane Line (m)",
  "Paper Plane Score",
  "Secret Number",
  "Number Guessing Score",
  "Math Difficulty",
  "Math Score",
  "Total Score"
];

function getSheet_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
  } else {
    // Update the header labels while keeping the existing data columns in place.
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function jsonp_(payload, callback) {
  const json = JSON.stringify(payload).replace(/</g, "\\u003c");
  if (callback) {
    if (!/^[A-Za-z_$][0-9A-Za-z_$]*$/.test(callback)) {
      throw new Error("Invalid callback name.");
    }
    return ContentService.createTextOutput(callback + "(" + json + ");")
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json)
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  const params = (e && e.parameter) || {};
  const callback = params.callback || "";

  try {
    // Allocate the ID centrally when a player starts. IDs are never reused,
    // even if a completed player's row is later deleted from the spreadsheet.
    if (params.action === "register") {
      const name = String(params.name || "").trim().replace(/\s+/g, " ");
      if (!name) throw new Error("Player name is required.");

      const lock = LockService.getScriptLock();
      lock.waitLock(10000);
      try {
        const sheet = getSheet_();
        const props = PropertiesService.getScriptProperties();
        let maxInSheet = 0;
        const lastRow = sheet.getLastRow();
        if (lastRow > 1) {
          const ids = sheet.getRange(2, 2, lastRow - 1, 1).getValues();
          ids.forEach(row => {
            const id = Number(row[0]);
            if (Number.isInteger(id) && id > maxInSheet) maxInSheet = id;
          });
        }
        const savedCounter = Number(props.getProperty("NEXT_PLAYER_NUMBER")) || 0;
        const nextNumber = Math.max(savedCounter, maxInSheet) + 1;
        props.setProperty("NEXT_PLAYER_NUMBER", String(nextNumber));
        return jsonp_({ ok: true, playerNumber: nextNumber, name: name }, callback);
      } finally {
        lock.releaseLock();
      }
    }

    // Default GET action: return the current spreadsheet records.
    const sheet = getSheet_();
    const players = [];
    const lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      const rows = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();
      rows.forEach(row => {
        const rawPlayerNumber = Number(row[1]);
        const playerNumber = Number.isInteger(rawPlayerNumber) && rawPlayerNumber > 0 ? rawPlayerNumber : 0;
        const name = String(row[2] || "").trim();
        const scores = [Number(row[5]), Number(row[7]), Number(row[9])];
        if (!name) return;
        if (!scores.every(score => Number.isInteger(score) && score >= 0 && score <= 5)) return;
        players.push({
          playerNumber: playerNumber,
          name: name,
          s: scores,
          totalScore: scores.reduce((a, b) => a + b, 0)
        });
      });
    }
    return jsonp_({ ok: true, players: players }, callback);
  } catch (error) {
    return jsonp_({ ok: false, error: error.message }, callback);
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    if (!e || !e.postData || !e.postData.contents) {
      throw new Error("No game record was received.");
    }
    const data = JSON.parse(e.postData.contents);
    const playerNumber = Number(data.player_number);
    const playerName = String(data.player_name || "").trim();
    const secretNumber = Number(data.secret_number);
    const scores = [Number(data.plane_score), Number(data.dice_score), Number(data.math_score)];

    if (!Number.isInteger(playerNumber) || playerNumber < 1) {
      throw new Error("A valid assigned player number is required.");
    }
    if (!playerName) throw new Error("Player name is required.");
    if (!Number.isInteger(secretNumber) || secretNumber < 1 || secretNumber > 10) {
      throw new Error("Secret Number must be a whole number from 1 to 10.");
    }
    if (!scores.every(score => Number.isInteger(score) && score >= 0 && score <= 5)) {
      throw new Error("Scores must be whole numbers from 0 to 5.");
    }

    const sheet = getSheet_();
    // Prevent accidental duplicate submission for the same allocated ID.
    const lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      const existingIds = sheet.getRange(2, 2, lastRow - 1, 1).getValues().flat().map(Number);
      if (existingIds.includes(playerNumber)) {
        throw new Error("This player ID has already submitted a result.");
      }
    }

    sheet.appendRow([
      new Date(),
      playerNumber,
      playerName,
      String(data.plane_design || ""),
      Number(data.plane_line_m) || "",
      scores[0],
      secretNumber,
      scores[1],
      String(data.math_difficulty || ""),
      scores[2],
      scores.reduce((a, b) => a + b, 0)
    ]);

    return ContentService.createTextOutput(JSON.stringify({ ok: true, player_number: playerNumber }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

function resetPlayerCounter() {
  const props = PropertiesService.getScriptProperties();

  props.deleteProperty("NEXT_PLAYER_NUMBER");

  SpreadsheetApp
    .openById(SPREADSHEET_ID)
    .getSheetByName(SHEET_NAME)
    .getRange("A2:K")
    .clearContent();

  Logger.log("Player counter reset. Next player will be #0001.");
}
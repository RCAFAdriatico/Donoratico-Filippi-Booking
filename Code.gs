// ================================================================
// DONORATICO BOOKING - APPS SCRIPT
// Training 4-5 Giugno 2026
// Versione semplificata: solo prenotazione, niente pagamenti/manleva
// ================================================================

const ADMIN_EMAIL = "rent@filippiboats.com";

const SHEET_BOOKINGS = "Prenotazioni";
const SHEET_CONFIG   = "Config";
const SHEET_CLUBS    = "Clubs";

// ================================================================
// ENTRY POINTS
// ================================================================
function doPost(e) {
  try {
    const data = JSON.parse(e.parameter.data);
    const action = data.action;

    if (action === "book")         return jsonResponse(handleBook(data));
    if (action === "cancel")       return jsonResponse(handleCancel(data));
    if (action === "getBookings")  return jsonResponse(handleGetBookings(data));
    if (action === "setConfig")    return jsonResponse(handleSetConfig(data));
    if (action === "summary")      return jsonResponse(handleSummary(data));
    if (action === "registerClub") return jsonResponse(handleRegisterClub(data));

    return jsonResponse({ ok: false, error: "Unknown action: " + action });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.toString() });
  }
}

function doGet(e) {
  return jsonResponse({ ok: true, msg: "Donoratico Booking API" });
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// ================================================================
// INIT (esegui UNA VOLTA dopo aver creato il foglio)
// ================================================================
function initSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // Sheet Prenotazioni
  let sBook = ss.getSheetByName(SHEET_BOOKINGS);
  if (!sBook) {
    sBook = ss.insertSheet(SHEET_BOOKINGS);
    sBook.appendRow([
      "Timestamp", "Club", "Email", "Telefono",
      "Specialita", "Giorno", "Sessione", "Inizio", "Fine",
      "DK", "SlotMin", "Stato", "Note"
    ]);
    sBook.getRange(1, 1, 1, 13).setFontWeight("bold");
  }

  // Sheet Clubs
  let sClubs = ss.getSheetByName(SHEET_CLUBS);
  if (!sClubs) {
    sClubs = ss.insertSheet(SHEET_CLUBS);
    sClubs.appendRow(["Club", "Email", "Telefono", "Data registrazione"]);
    sClubs.getRange(1, 1, 1, 4).setFontWeight("bold");
  }

  // Sheet Config
  let sCfg = ss.getSheetByName(SHEET_CONFIG);
  if (!sCfg) {
    sCfg = ss.insertSheet(SHEET_CONFIG);
    sCfg.appendRow(["chiave", "valore", "descrizione"]);
    sCfg.getRange(1, 1, 1, 3).setFontWeight("bold");

    const defaultConfig = [
      ["max_1x", 20, "Max 1x per slot"],
      ["max_2x", 20, "Max 2x per slot"],
      ["admin_password", "Donoratico2026", "Password admin app"],
      ["admin_user", "FilippiDonoratico26", "Username admin"],
      ["event_name", "Donoratico Training 2026", "Nome evento"],
      ["event_dates", "4-5 Giugno 2026", "Date evento"],
      ["contact_email", "rent@filippiboats.com", "Email contatto"],
    ];
    defaultConfig.forEach(row => sCfg.appendRow(row));
  }

  return "✅ Fogli inizializzati. Foglio ID: " + ss.getId();
}

// ================================================================
// HANDLERS
// ================================================================
function handleBook(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_BOOKINGS);
  const ts = new Date();

  const slotLines = [];

  data.slots.forEach(slot => {
    sheet.appendRow([
      ts, data.club, data.email || "", data.phone || "",
      slot.boat, slot.dayLabel, slot.sessLabel, slot.start, slot.end,
      slot.dk, slot.slotMin, "Confermato", ""
    ]);
    slotLines.push("- " + slot.boat + " | " + slot.dayLabel + " (" + slot.sessLabel + ") | "
      + slot.start + "-" + slot.end);
  });

  registerClubIfNew(data);

  const corpo =
    "Nuova prenotazione Donoratico\n\n" +
    "Club: " + data.club + "\n" +
    "Email: " + (data.email || "-") + "\n" +
    "Telefono: " + (data.phone || "-") + "\n\n" +
    "SLOT PRENOTATI:\n" + slotLines.join("\n") + "\n\n" +
    "Donoratico Training 4-5 Giugno 2026";

  try {
    GmailApp.sendEmail(
      ADMIN_EMAIL,
      "Nuova prenotazione Donoratico - " + data.club,
      corpo,
      { name: "Donoratico Booking", replyTo: data.email || ADMIN_EMAIL }
    );
  } catch(e) {
    Logger.log("Errore invio email: " + e);
  }

  return { ok: true };
}

function handleCancel(data) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_BOOKINGS);
  const rows = sheet.getDataRange().getValues();
  let cancelled = 0;
  for (let i = rows.length - 1; i > 0; i--) {
    const r = rows[i];
    if (r[1] === data.club && r[4] === data.boat &&
        String(r[9]) === String(data.dk) && Number(r[10]) === Number(data.slotMin)) {
      sheet.deleteRow(i + 1);
      cancelled++;
    }
  }
  return { ok: true, cancelled: cancelled };
}

function handleGetBookings(data) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_BOOKINGS);
  const rows = sheet.getDataRange().getValues();
  const bookings = [];
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    bookings.push({
      timestamp: r[0], club: r[1], email: r[2], phone: r[3],
      boat: r[4], dayLabel: r[5], sessLabel: r[6], start: r[7], end: r[8],
      dk: r[9], slotMin: r[10], status: r[11], notes: r[12],
    });
  }
  return { ok: true, bookings: bookings };
}

function handleSetConfig(data) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_CONFIG);
  if (!sheet) return { ok: false, error: "Config sheet missing" };
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === data.key) {
      sheet.getRange(i + 1, 2).setValue(data.value);
      return { ok: true, updated: true };
    }
  }
  sheet.appendRow([data.key, data.value, data.description || ""]);
  return { ok: true, created: true };
}

function handleSummary(data) {
  try {
    GmailApp.sendEmail(ADMIN_EMAIL,
      data.subject || "Riepilogo prenotazioni Donoratico",
      data.message || "Nessuna prenotazione",
      { name: "Donoratico Booking" });
  } catch(e) { Logger.log("Errore mail summary: " + e); }
  return { ok: true };
}

function handleRegisterClub(data) {
  registerClubIfNew(data);
  return { ok: true };
}

function registerClubIfNew(data) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_CLUBS);
  if (!sheet) return;
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === data.club) return;
  }
  sheet.appendRow([data.club, data.email || "", data.phone || "", new Date()]);
}

// ================================================================
// TEST FUNCTIONS
// ================================================================
function testEmail() {
  try {
    GmailApp.sendEmail(
      ADMIN_EMAIL,
      "TEST Donoratico - " + new Date().toLocaleString(),
      "Mail di test Donoratico. Se la ricevi, GmailApp funziona.",
      { name: "Donoratico Booking" }
    );
    Logger.log("Mail test inviata a " + ADMIN_EMAIL);
  } catch(e) {
    Logger.log("ERRORE: " + e);
  }
}

function checkQuota() {
  const remaining = MailApp.getRemainingDailyQuota();
  Logger.log("Mail rimaste oggi: " + remaining);
}

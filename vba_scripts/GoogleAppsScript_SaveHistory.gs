/**
 * GoogleAppsScript_SaveHistory.gs (v3.0 — Clean 4-Sheet Edition, NO _Database!)
 * Optional helper for Google Sheets Desktop & Mobile Portrait Editions.
 * Syncs daily dashboard checkboxes directly with Sheet 3 ('📚 Kho Từ Vựng')
 * and provides 1-click Flashcard hide/show menu commands.
 */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("🐾 Vocab Tracker")
    .addItem("Dong bo tich hom nay vao Kho Tu Vung", "syncTodayToVocab")
    .addItem("Bat/Tat Che Nghia (Flashcard)", "toggleHideMeaning")
    .addItem("Bat/Tat Che Tu (Flashcard)", "toggleHideWord")
    .addToUi();
}

function syncTodayToVocab() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var dash = ss.getSheets()[1];  // Sheet 2: Dashboard
  var vocab = ss.getSheets()[2]; // Sheet 3: Kho Tu Vung
  if (!dash || !vocab) return;

  var dtVal = dash.getRange("G8").getValue();
  var dt = (dtVal instanceof Date) ? dtVal : new Date();
  var checks = dash.getRange("F16:F25").getValues();
  var words = dash.getRange("G16:G25").getValues();

  var lastRow = Math.max(8, vocab.getLastRow());
  var existing = vocab.getRange(8, 3, lastRow - 7, 1).getValues();
  var updated = 0;

  for (var i = 0; i < 10; i++) {
    var w = String(words[i][0] || "").trim();
    if (!w) continue;
    var ok = (String(checks[i][0]).trim() === "☑");
    for (var r = 0; r < existing.length; r++) {
      if (String(existing[r][0] || "").trim().toLowerCase() === w.toLowerCase()) {
        vocab.getRange(8 + r, 9).setValue(dt);
        vocab.getRange(8 + r, 10).setValue(ok ? "Thuộc lòng" : "Mới học");
        updated++;
        break;
      }
    }
  }
  SpreadsheetApp.getActive().toast("Da dong bo " + updated + " tu vao Kho Tu Vung!", "Vocab Tracker", 4);
}

function toggleHideMeaning() {
  var vocab = SpreadsheetApp.getActiveSpreadsheet().getSheets()[2];
  var c = vocab.getRange("D5");
  c.setValue(c.getValue() === "ĐANG BẬT" ? "TẮT" : "ĐANG BẬT");
}

function toggleHideWord() {
  var vocab = SpreadsheetApp.getActiveSpreadsheet().getSheets()[2];
  var c = vocab.getRange("G5");
  c.setValue(c.getValue() === "ĐANG BẬT" ? "TẮT" : "ĐANG BẬT");
}

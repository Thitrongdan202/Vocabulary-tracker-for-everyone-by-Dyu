/**
 * GoogleAppsScript_SaveHistory.gs — Optional 1-Click Helper for Google Sheets Edition & Mobile Portrait
 * Vocabulary Tracker for Everyone by Dyu (v4.0 — 4 Clean Sheets, Native Checkboxes!)
 *
 * Cách cài đặt (10 giây):
 *   1. Mở file trên Google Sheets -> Tiện ích mở rộng (Extensions) -> Apps Script.
 *   2. Dán toàn bộ code này -> Lưu -> Chạy hàm `setupVocabTracker()` 1 lần.
 *   3. Tự động bật Native Checkboxes 1-chạm + thêm menu "🐾 Dyu Vocab" để đồng bộ ngày học & SRS!
 */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🐾 Dyu Vocab')
    .addItem('✨ Bật Native Checkbox 1-chạm', 'setupVocabTracker')
    .addItem('💾 Lưu ngày hôm nay vào Kho Từ Vựng', 'syncDashboardToVocab')
    .addItem('📅 Nạp từ vựng theo ngày đang chọn', 'loadSelectedDateFromVocab')
    .addToUi();
}

function setupVocabTracker() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const dash = ss.getSheets()[1]; // Sheet 2: Dashboard
  const isMobile = dash.getMaxColumns() <= 20 && dash.getRange('B32').getValue().toString().indexOf('TÍCH') !== -1;

  if (isMobile) {
    dash.getRange('B34:B43').insertCheckboxes();
  } else {
    dash.getRange('F16:F25').insertCheckboxes();
    dash.getRange('B30:B35').insertCheckboxes();
  }
  SpreadsheetApp.getActive().toast('Đã kích hoạt Checkbox 1-chạm mượt mà!', '🐾 Dyu Vocab', 4);
}

function onEdit(e) {
  if (!e || !e.range) return;
  const sh = e.range.getSheet();
  const ss = e.source;
  if (sh.getIndex() !== 2) return; // Dashboard only

  // 1-click SRS review on Desktop Dashboard B30:B35
  const r = e.range.getRow();
  const c = e.range.getColumn();
  if (c === 2 && r >= 30 && r <= 35 && e.value === 'TRUE') {
    const word = sh.getRange(r, 3).getValue().toString().trim();
    if (!word) {
      e.range.setValue(false);
      return;
    }
    const voc = ss.getSheets()[2];
    const lastR = Math.max(8, voc.getLastRow());
    const words = voc.getRange(8, 3, lastR - 7, 1).getValues();
    const curDt = sh.getRange('G8').getValue() || new Date();
    for (let i = 0; i < words.length; i++) {
      if (words[i][0].toString().trim().toLowerCase() === word.toLowerCase()) {
        const vr = 8 + i;
        const rev = (Number(voc.getRange(vr, 11).getValue()) || 0) + 1;
        const curLvl = voc.getRange(vr, 10).getValue().toString().trim();
        const nextLvl = curLvl === 'Mới học' ? 'Đang ôn' : (rev >= 3 ? 'Thuộc lòng' : 'Đang ôn');
        voc.getRange(vr, 10).setValue(nextLvl);
        voc.getRange(vr, 11).setValue(rev);
        voc.getRange(vr, 15).setValue(curDt); // Col O: LastReviewDate
        break;
      }
    }
    e.range.setValue(false);
    ss.toast('★ Đã ghi nhận ôn SRS (+1 lượt) & cập nhật lịch ôn tiếp theo!', '🐾 Dyu Vocab', 3);
  }
}

function syncDashboardToVocab() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const dash = ss.getSheets()[1];
  const voc = ss.getSheets()[2];
  const isMobile = dash.getRange('B32').getValue().toString().indexOf('TÍCH') !== -1;

  const curDt = dash.getRange(isMobile ? 'D8' : 'G8').getValue() || new Date();
  const lastR = Math.max(8, voc.getLastRow());
  const existing = voc.getRange(8, 3, lastR - 7, 1).getValues().map(x => x[0].toString().trim().toLowerCase());

  for (let i = 0; i < 10; i++) {
    const chk = dash.getRange(isMobile ? 34 + i : 16 + i, isMobile ? 2 : 6).getValue() === true;
    const word = dash.getRange(isMobile ? 34 + i : 16 + i, isMobile ? 3 : 7).getValue().toString().trim();
    if (!word) continue;
    const idx = existing.indexOf(word.toLowerCase());
    if (idx !== -1) {
      const vr = 8 + idx;
      voc.getRange(vr, 9).setValue(curDt);
      voc.getRange(vr, 10).setValue(chk ? 'Thuộc lòng' : 'Mới học');
      if (chk && Number(voc.getRange(vr, 11).getValue()) < 1) {
        voc.getRange(vr, 11).setValue(1);
      }
    }
  }
  ss.toast('💾 Đã lưu tiến độ ngày học vào 📚 Kho Từ Vựng!', '🐾 Dyu Vocab', 3);
}

function loadSelectedDateFromVocab() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const dash = ss.getSheets()[1];
  const voc = ss.getSheets()[2];
  const isMobile = dash.getRange('B32').getValue().toString().indexOf('TÍCH') !== -1;

  const targetDt = dash.getRange(isMobile ? 'D8' : 'G8').getValue();
  if (!(targetDt instanceof Date)) return;
  const tz = ss.getSpreadsheetTimeZone();
  const key = Utilities.formatDate(targetDt, tz, 'yyyy-MM-dd');

  const lastR = Math.max(8, voc.getLastRow());
  const data = voc.getRange(8, 3, lastR - 7, 9).getValues();
  let slot = 0;
  for (let i = 0; i < data.length && slot < 10; i++) {
    const dt = data[i][6];
    if (data[i][0] && dt instanceof Date && Utilities.formatDate(dt, tz, 'yyyy-MM-dd') === key) {
      const rr = isMobile ? 34 + slot : 16 + slot;
      dash.getRange(rr, isMobile ? 2 : 6).setValue(data[i][7] === 'Thuộc lòng');
      dash.getRange(rr, isMobile ? 3 : 7).setValue(data[i][0]);
      dash.getRange(rr, isMobile ? 4 : 9).setValue(data[i][1]);
      dash.getRange(rr, isMobile ? 5 : 11).setValue(data[i][3]);
      slot++;
    }
  }
  while (slot < 10) {
    const rr = isMobile ? 34 + slot : 16 + slot;
    dash.getRange(rr, isMobile ? 2 : 6).setValue(false);
    dash.getRange(rr, isMobile ? 3 : 7).setValue('');
    dash.getRange(rr, isMobile ? 4 : 9).setValue('');
    dash.getRange(rr, isMobile ? 5 : 11).setValue('');
    slot++;
  }
  ss.toast('📅 Đã nạp dữ liệu ngày ' + key, '🐾 Dyu Vocab', 3);
}

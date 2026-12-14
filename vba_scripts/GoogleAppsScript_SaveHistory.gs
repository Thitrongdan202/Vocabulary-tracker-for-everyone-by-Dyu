/**
 * GoogleAppsScript_SaveHistory.gs — Optional 1-Click Helper for Google Sheets Edition & Mobile Portrait
 * Vocabulary Tracker for Everyone by Dyu (v4.5 — 4 Clean Sheets, Native Checkboxes, 2-Way Sync & Dice Roll!)
 *
 * Cách cài đặt (10 giây):
 *   1. Mở file trên Google Sheets -> Tiện ích mở rộng (Extensions) -> Apps Script.
 *   2. Dán toàn bộ code này -> Lưu -> Chạy hàm `setupVocabTracker()` 1 lần.
 *   3. Menu "🐾 Dyu Vocab" sẽ xuất hiện gồm: Bật Checkbox 1-chạm, 🎲 Đổ Xúc Xắc (Random từ), Lưu/Nạp ngày học & SRS!
 */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🐾 Dyu Vocab')
    .addItem('🎲 Đổ Xúc Xắc (Random 10 từ cần ôn)', 'rollDiceRandomWords')
    .addItem('✨ Bật Native Checkbox 1-chạm', 'setupVocabTracker')
    .addItem('💾 Lưu ngày hôm nay vào Kho Từ Vựng', 'syncDashboardToVocab')
    .addItem('📅 Nạp từ vựng theo ngày đang chọn', 'loadSelectedDateFromVocab')
    .addToUi();
}

function setupVocabTracker() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const dash = ss.getSheets()[1]; // Sheet 2: Dashboard
  const isMobile = dash.getRange('B32').getValue().toString().indexOf('TÍCH') !== -1;

  if (isMobile) {
    dash.getRange('B34:B43').insertCheckboxes();
  } else {
    dash.getRange('F16:F25').insertCheckboxes();
    dash.getRange('B30:B35').insertCheckboxes();
  }
  ss.toast('Đã kích hoạt Checkbox 1-chạm & menu 🎲 Đổ Xúc Xắc!', '🐾 Dyu Vocab', 4);
}

function _fisherYates(arr) {
  for (let i = arr.length - 1; i > 0; i--) {
    const j = Math.floor(Math.random() * (i + 1));
    [arr[i], arr[j]] = [arr[j], arr[i]];
  }
  return arr;
}

function _autoPromoteNewWords(voc) {
  const lastR = Math.max(8, voc.getLastRow());
  const words = voc.getRange(8, 3, lastR - 7, 1).getValues();
  const levels = voc.getRange(8, 10, lastR - 7, 1).getValues();
  let reviewing = 0;
  for (let i = 0; i < words.length; i++) {
    if (words[i][0] && levels[i][0].toString().trim() === 'Đang ôn') reviewing++;
  }
  if (reviewing > 0) return 0;
  let promoted = 0;
  for (let i = 0; i < words.length && promoted < 10; i++) {
    if (words[i][0] && levels[i][0].toString().trim() === 'Mới học') {
      voc.getRange(8 + i, 10).setValue('Đang ôn');
      promoted++;
    }
  }
  return promoted;
}

function rollDiceRandomWords() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const dash = ss.getSheets()[1];
  const voc = ss.getSheets()[2];
  const isMobile = dash.getRange('B32').getValue().toString().indexOf('TÍCH') !== -1;

  const chkCol = isMobile ? 2 : 6;
  const wordCol = isMobile ? 3 : 7;
  const startRow = isMobile ? 34 : 16;
  const target = Number(dash.getRange(isMobile ? 'D9' : 'J8').getValue()) || 8;

  let doneCnt = 0;
  const kept = new Set();
  const slots = [];
  for (let i = 0; i < 10; i++) {
    const r = startRow + i;
    const w = dash.getRange(r, wordCol).getValue().toString().trim();
    const c = dash.getRange(r, chkCol).getValue() === true;
    if (w && c) doneCnt++;
  }
  const isPartial = doneCnt > 0 && doneCnt < target;
  for (let i = 0; i < 10; i++) {
    const r = startRow + i;
    const w = dash.getRange(r, wordCol).getValue().toString().trim();
    const c = dash.getRange(r, chkCol).getValue() === true;
    if (isPartial && w && c) {
      kept.add(w.toLowerCase());
    } else {
      slots.push(r);
    }
  }

  const lastR = Math.max(8, voc.getLastRow());
  const rows = voc.getRange(8, 3, lastR - 7, 8).getValues();
  const poolA = [], poolB = [], poolC = [];
  rows.forEach(row => {
    const w = row[0].toString().trim();
    if (!w || kept.has(w.toLowerCase())) return;
    const lvl = row[7].toString().trim();
    if (lvl === 'Đang ôn') poolA.push(w);
    else if (lvl === 'Mới học') poolB.push(w);
    else poolC.push(w);
  });

  const picked = [..._fisherYates(poolA), ..._fisherYates(poolB), ..._fisherYates(poolC)];
  slots.forEach((r, idx) => {
    dash.getRange(r, chkCol).setValue(false);
    dash.getRange(r, wordCol).setValue(idx < picked.length ? picked[idx] : '');
  });

  ss.toast(
    isPartial
      ? '🎲 Đã giữ các từ đã thuộc & đổi mới các dòng chưa tích!'
      : '🎲 Đã rút ngẫu nhiên 10 từ cần ôn — bấm lại để đổi bộ khác!',
    '🐾 Dyu Vocab',
    4
  );
}

function onEdit(e) {
  if (!e || !e.range) return;
  const sh = e.range.getSheet();
  const ss = e.source;
  if (sh.getIndex() !== 2) return;

  const isMobile = sh.getRange('B32').getValue().toString().indexOf('TÍCH') !== -1;
  const r = e.range.getRow();
  const c = e.range.getColumn();
  const voc = ss.getSheets()[2];
  const curDt = sh.getRange(isMobile ? 'D8' : 'G8').getValue() || new Date();

  // 2-way sync on Daily Checklist checkbox click
  const chkCol = isMobile ? 2 : 6;
  const wordCol = isMobile ? 3 : 7;
  const startRow = isMobile ? 34 : 16;
  if (c === chkCol && r >= startRow && r < startRow + 10) {
    const word = sh.getRange(r, wordCol).getValue().toString().trim();
    if (!word) return;
    const checked = e.value === 'TRUE';
    const lastR = Math.max(8, voc.getLastRow());
    const words = voc.getRange(8, 3, lastR - 7, 1).getValues();
    for (let i = 0; i < words.length; i++) {
      if (words[i][0].toString().trim().toLowerCase() === word.toLowerCase()) {
        const vr = 8 + i;
        if (checked) {
          voc.getRange(vr, 10).setValue('Thuộc lòng');
          voc.getRange(vr, 11).setValue((Number(voc.getRange(vr, 11).getValue()) || 0) + 1);
          voc.getRange(vr, 15).setValue(curDt);
          const promo = _autoPromoteNewWords(voc);
          if (promo > 0) ss.toast(`🌱 Xong đợt ôn! Đã tự động đẩy ${promo} từ 'Mới học' sang 'Đang ôn'!`, '🐾 Dyu Vocab', 4);
        } else {
          voc.getRange(vr, 10).setValue('Đang ôn');
        }
        break;
      }
    }
    return;
  }

  // 1-click SRS review on Desktop Dashboard B30:B35
  if (!isMobile && c === 2 && r >= 30 && r <= 35 && e.value === 'TRUE') {
    const word = sh.getRange(r, 3).getValue().toString().trim();
    if (!word) { e.range.setValue(false); return; }
    const lastR = Math.max(8, voc.getLastRow());
    const words = voc.getRange(8, 3, lastR - 7, 1).getValues();
    for (let i = 0; i < words.length; i++) {
      if (words[i][0].toString().trim().toLowerCase() === word.toLowerCase()) {
        const vr = 8 + i;
        const rev = (Number(voc.getRange(vr, 11).getValue()) || 0) + 1;
        const curLvl = voc.getRange(vr, 10).getValue().toString().trim();
        const nextLvl = curLvl === 'Mới học' ? 'Đang ôn' : (rev >= 3 ? 'Thuộc lòng' : 'Đang ôn');
        voc.getRange(vr, 10).setValue(nextLvl);
        voc.getRange(vr, 11).setValue(rev);
        voc.getRange(vr, 15).setValue(curDt);
        if (nextLvl === 'Thuộc lòng') _autoPromoteNewWords(voc);
        break;
      }
    }
    e.range.setValue(false);
    ss.toast('★ Đã ghi nhận ôn SRS (+1 lượt) & cập nhật lịch ôn mới!', '🐾 Dyu Vocab', 3);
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
      voc.getRange(vr, 10).setValue(chk ? 'Thuộc lòng' : 'Đang ôn');
      if (chk) {
        voc.getRange(vr, 15).setValue(curDt);
        if (Number(voc.getRange(vr, 11).getValue()) < 1) voc.getRange(vr, 11).setValue(1);
      }
    }
  }
  _autoPromoteNewWords(voc);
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
      slot++;
    }
  }
  while (slot < 10) {
    const rr = isMobile ? 34 + slot : 16 + slot;
    dash.getRange(rr, isMobile ? 2 : 6).setValue(false);
    dash.getRange(rr, isMobile ? 3 : 7).setValue('');
    slot++;
  }
  ss.toast('📅 Đã nạp dữ liệu ngày ' + key, '🐾 Dyu Vocab', 3);
}

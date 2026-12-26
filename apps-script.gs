// Lưu kết quả các nhóm cho trò chơi "Khu vườn của bé"
const SHEET_NAME = 'KetQua';
const HEADER = ['Nhóm', 'Số sao', 'Số thẻ nhầm', 'Thời gian (ms)'];

function getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) sh.appendRow(HEADER);
  return sh;
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// Màn hình giáo viên lấy kết quả
function doGet() {
  try {
    const rows = getSheet().getDataRange().getValues().slice(1);
    const results = rows.map(r => ({ group: r[0], stars: r[1], wrong: r[2], time: r[3] }));
    return json({ ok: true, results: results });
  } catch (err) {
    return json({ ok: false, error: String(err) });
  }
}

// Lưu kết quả một nhóm, hoặc xóa hết
function doPost(e) {
  const lock = LockService.getScriptLock();   // nhiều nhóm gửi cùng lúc thì xếp hàng
  try {
    lock.waitLock(20000);
    const d = JSON.parse(e.postData.contents);
    const sh = getSheet();

    if (d.action === 'reset') {
      if (sh.getLastRow() > 1) sh.deleteRows(2, sh.getLastRow() - 1);
      return json({ ok: true });
    }

    if (d.action === 'save') {
      const group = Number(d.group), stars = Number(d.stars), wrong = Number(d.wrong);
      if (!group || !stars) return json({ ok: false, error: 'bad_data' });
      const row = [group, stars, wrong, Number(d.time) || Date.now()];
      const groups = sh.getDataRange().getValues().map(r => r[0]);
      const i = groups.indexOf(group);
      // mỗi nhóm một dòng: chơi lại thì ghi đè
      if (i > 0) sh.getRange(i + 1, 1, 1, row.length).setValues([row]);
      else sh.appendRow(row);
      return json({ ok: true });
    }

    return json({ ok: false, error: 'unknown_action' });
  } catch (err) {
    return json({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

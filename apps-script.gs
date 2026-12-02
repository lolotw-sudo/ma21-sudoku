/**
 * 數獨花園：遊玩紀錄（誰、哪一天、玩了幾題）
 * 用法：Google 試算表 → 擴充功能 → Apps Script → 貼上本檔 → 部署 → 新增部署作業 → 網頁應用程式
 *       執行身分：我　／　誰可以存取：所有人 → 部署 → 複製「網頁應用程式網址」
 */
function doPost(e) {
  const data = JSON.parse(e.postData.contents);          // {name, date}
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName('紀錄') || ss.insertSheet('紀錄');
  if (sh.getLastRow() === 0) sh.appendRow(['日期', '名字', '題數']);
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const rows = sh.getDataRange().getValues();
    for (let r = 1; r < rows.length; r++) {
      const d = rows[r][0] instanceof Date ? Utilities.formatDate(rows[r][0], 'Asia/Taipei', 'yyyy-MM-dd') : String(rows[r][0]);
      if (d === data.date && rows[r][1] === data.name) { sh.getRange(r + 1, 3).setValue(Number(rows[r][2]) + 1); return ok(); }
    }
    sh.appendRow([data.date, data.name, 1]);
    return ok();
  } finally { lock.releaseLock(); }
}
function ok() { return ContentService.createTextOutput('ok'); }

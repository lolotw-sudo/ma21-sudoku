/**
 * 數獨花園：遊玩紀錄（誰、哪一天、玩了幾題）
 * 第一次收到資料時，會自動在你的雲端硬碟建立「數獨花園紀錄」試算表。
 * 想知道試算表在哪：瀏覽器打開部署網址（結尾 /exec），會顯示試算表連結。
 */
function getSheet_() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('SHEET_ID'), ss = null;
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; } }
  if (!ss) {
    try { ss = SpreadsheetApp.getActiveSpreadsheet(); } catch (e) { ss = null; }   // 若是從試算表裡開的 Apps Script
    if (!ss) ss = SpreadsheetApp.create('數獨花園紀錄');
    props.setProperty('SHEET_ID', ss.getId());
  }
  const sh = ss.getSheetByName('紀錄') || ss.insertSheet('紀錄');
  if (sh.getLastRow() === 0) { sh.appendRow(['日期', '名字', '題數']); sh.setFrozenRows(1); }
  return sh;
}
function doPost(e) {
  const data = JSON.parse(e.postData.contents);          // {name, date}
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const sh = getSheet_();
    const rows = sh.getDataRange().getValues();
    for (let r = 1; r < rows.length; r++) {
      const d = rows[r][0] instanceof Date ? Utilities.formatDate(rows[r][0], 'Asia/Taipei', 'yyyy-MM-dd') : String(rows[r][0]);
      if (d === data.date && rows[r][1] === data.name) { sh.getRange(r + 1, 3).setValue(Number(rows[r][2]) + 1); return text_('ok'); }
    }
    sh.appendRow([data.date, data.name, 1]);
    sh.getRange(sh.getLastRow(), 1).setNumberFormat('@');   // 日期以文字保存，避免被自動改格式
    return text_('ok');
  } finally { lock.releaseLock(); }
}
function doGet() { return text_('數獨花園紀錄：' + getSheet_().getParent().getUrl()); }
function text_(s) { return ContentService.createTextOutput(s); }

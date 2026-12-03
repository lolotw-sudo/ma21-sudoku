/**
 * 數獨花園：遊玩紀錄＋花園
 * 「紀錄」分頁：日期｜名字｜題數｜第幾座花園｜長出樹
 * 「花園」分頁：開滿的花園，每座一列（第 7 欄是城市），點「看花園」可以畫出那座花園、存成圖片
 * 「存檔」分頁：每個名字一列，存最新進度；換手機／換瀏覽器時讀回來。兩台裝置進度不同時，保留種得比較多的那份
 * 更新這份程式後：部署 → 管理部署作業 → 編輯（鉛筆）→ 版本選「新版本」→ 部署（網址不變）
 */
const VIEW_URL = 'https://lolotw-sudo.github.io/ma21-sudoku/garden.html';

function book_() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('SHEET_ID'), ss = null;
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; } }
  if (!ss) {
    try { ss = SpreadsheetApp.getActiveSpreadsheet(); } catch (e) { ss = null; }   // 若是從試算表裡開的 Apps Script
    if (!ss) ss = SpreadsheetApp.create('數獨花園紀錄');
    props.setProperty('SHEET_ID', ss.getId());
  }
  return ss;
}
function tab_(name, head) {
  const ss = book_(), sh = ss.getSheetByName(name) || ss.insertSheet(name);
  const cur = sh.getLastRow() ? sh.getRange(1, 1, 1, head.length).getValues()[0] : [];
  if (head.some((h, i) => cur[i] !== h)) { sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold'); sh.setFrozenRows(1); }
  return sh;
}
const recSheet_ = () => tab_('紀錄', ['日期', '名字', '題數', '第幾座花園', '長出樹']);
const gardenSheet_ = () => tab_('花園', ['日期', '名字', '第幾座', '樹', '看花園', '花園資料（程式用，請勿修改）', '城市']);
const snapSheet_ = () => tab_('存檔', ['名字', '進度（花的總數）', '更新時間', '裝置', '存檔資料（程式用，請勿修改）']);
const day_ = v => v instanceof Date ? Utilities.formatDate(v, 'Asia/Taipei', 'yyyy-MM-dd') : String(v);

function doPost(e) {
  const data = JSON.parse(e.postData.contents);
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    if (data.kind === 'garden') saveGarden_(data); else if (data.kind === 'snap') saveSnap_(data); else addPlay_(data);
    return text_('ok');
  } finally { lock.releaseLock(); }
}

// 玩完一題：同一天同一人累加題數
function addPlay_(data) {
  const sh = recSheet_(), rows = sh.getDataRange().getValues();
  for (let r = 1; r < rows.length; r++) {
    if (day_(rows[r][0]) === data.date && rows[r][1] === data.name) {
      sh.getRange(r + 1, 3).setValue(Number(rows[r][2]) + 1);
      if (data.garden) sh.getRange(r + 1, 4).setValue(data.garden);
      if (data.tree) { const old = String(rows[r][4] || ''); sh.getRange(r + 1, 5).setValue(old ? old + '、' + data.tree : data.tree); }
      return;
    }
  }
  sh.appendRow([data.date, data.name, 1, data.garden || '', data.tree || '']);
  sh.getRange(sh.getLastRow(), 1).setNumberFormat('@');   // 日期以文字保存，避免被自動改格式
}

// 存檔：同一個名字只留一列；新的進度比較少就不蓋掉（以最佳紀錄為準）
function saveSnap_(data) {
  const sh = snapSheet_(), rows = sh.getDataRange().getValues();
  const row = [data.name, Number(data.prog) || 0, new Date(), data.dev || '', JSON.stringify(data.s)];
  for (let r = 1; r < rows.length; r++) {
    if (rows[r][0] === data.name) {
      if ((Number(data.prog) || 0) < Number(rows[r][1]) && data.dev !== rows[r][3]) return;
      sh.getRange(r + 1, 1, 1, 5).setValues([row]); return;
    }
  }
  sh.appendRow(row);
}
function snapOf_(name) {
  const rows = snapSheet_().getDataRange().getValues();
  for (let r = 1; r < rows.length; r++) if (rows[r][0] === name) return { prog: Number(rows[r][1]), dev: rows[r][3], s: JSON.parse(rows[r][4]) };
  return null;
}

// 開滿一座花園：同一人同一座只留一列（已經有了，只讓存檔那台裝置覆蓋）
function saveGarden_(data) {
  const sh = gardenSheet_(), rows = sh.getDataRange().getValues();
  const snap = data.dev ? snapOf_(data.name) : null;
  const link = VIEW_URL + '?name=' + encodeURIComponent(data.name) + '&n=' + data.garden;
  const row = [data.date, data.name, data.garden, data.tree, '=HYPERLINK("' + link + '","看花園")', JSON.stringify(data.g), data.city || ''];
  for (let r = 1; r < rows.length; r++) {
    if (rows[r][1] === data.name && Number(rows[r][2]) === Number(data.garden)) {
      if (!snap || snap.dev === data.dev) sh.getRange(r + 1, 1, 1, 7).setValues([row]);
      return;
    }
  }
  sh.appendRow(row);
  sh.getRange(sh.getLastRow(), 1).setNumberFormat('@');
}

// garden.html 用：?name=舅舅奶奶&n=1 → 那座花園的資料；沒帶參數 → 顯示試算表連結
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.ping) return text_('garden-ok snap-ok');   // 讓遊戲知道這版會收花園、會存檔
  if (p.restore && p.name) {   // 換裝置：讀回存檔＋這個名字所有開滿的花園
    const snap = snapOf_(p.name);
    if (!snap) return json_({ none: true });
    const gardens = gardenSheet_().getDataRange().getValues().slice(1)
      .filter(x => x[1] === p.name)
      .map(x => ({ n: Number(x[2]), date: day_(x[0]), g: JSON.parse(x[5]) }))
      .sort((a, b) => a.n - b.n);
    return json_({ prog: snap.prog, dev: snap.dev, s: snap.s, gardens: gardens });
  }
  if (p.name && p.n) {
    const rows = gardenSheet_().getDataRange().getValues();
    for (let r = 1; r < rows.length; r++) {
      if (rows[r][1] === p.name && Number(rows[r][2]) === Number(p.n)) {
        return json_({ date: day_(rows[r][0]), name: rows[r][1], n: Number(rows[r][2]), treeName: rows[r][3], g: JSON.parse(rows[r][5]) });
      }
    }
    return json_({ error: 'notfound' });
  }
  return text_('數獨花園紀錄：' + book_().getUrl());
}
function text_(s) { return ContentService.createTextOutput(s); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

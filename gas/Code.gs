/** 取得儲存姓名的試算表:優先使用繫結試算表,否則自動建立並記住 ID */
function getSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    var props = PropertiesService.getScriptProperties();
    var id = props.getProperty('SHEET_ID');
    if (id) {
      ss = SpreadsheetApp.openById(id);
    } else {
      ss = SpreadsheetApp.create('姓名登記');
      props.setProperty('SHEET_ID', ss.getId());
    }
  }
  var sheet = ss.getSheetByName('names') || ss.insertSheet('names');
  if (sheet.getLastRow() === 0) sheet.appendRow(['時間', '姓名']);
  return sheet;
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('姓名登記')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** 由前端 google.script.run 呼叫 */
function saveName(name) {
  name = String(name || '').trim();
  if (!name) throw new Error('請輸入姓名');
  if (name.length > 50) throw new Error('姓名不可超過 50 字');
  // 避免試算表公式注入
  if (/^[=+\-@]/.test(name)) name = "'" + name;
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    getSheet_().appendRow([new Date(), name]);
  } finally {
    lock.releaseLock();
  }
  return { ok: true, name: name };
}
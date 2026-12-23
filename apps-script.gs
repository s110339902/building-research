/** @OnlyCurrentDoc
 * 接收建築網站的搜尋關鍵字，寫進這份試算表。只存關鍵字、篇數、時間，不存是誰搜的。
 */
const DAILY_LIMIT = 1000; // 一天最多記幾筆，避免被灌爆

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const d = JSON.parse(e.postData.contents);
    if (typeof d.q !== 'string') return done('skip');
    const q = d.q.replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, 60);
    if (q.length < 2) return done('skip');
    lock.waitLock(10000);
    const p = PropertiesService.getScriptProperties();
    const day = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd');
    const used = p.getProperty('day') === day ? Number(p.getProperty('used')) : 0;
    if (used >= DAILY_LIMIT) return done('limit');
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
    const row = sheet.getLastRow() + 1;
    if (row > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), 200);
    const time = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd HH:mm');
    const cats = ['全部', '法規', '開發與銷售', '設計整合', '製造圖與施工', '案例與經驗'];
    // 先設成純文字，「=」開頭的內容才不會被當成公式
    sheet.getRange(row, 1, 1, 5).setNumberFormat('@').setValues([[
      time, q, String(Math.max(0, Math.floor(Number(d.n) || 0))),
      d.full === true ? '是' : '否', cats.includes(d.cat) ? d.cat : '全部']]);
    p.setProperties({ day: day, used: String(used + 1) });
    return done('ok');
  } catch (err) {
    return done('error');
  } finally {
    lock.releaseLock();
  }
}

function doGet() { return done('ready'); }
function done(s) { return ContentService.createTextOutput(s); }

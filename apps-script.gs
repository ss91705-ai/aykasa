/**
 * AYKASA 團購｜訂單寫入 Google Sheet
 * 用法：
 * 1. 開一個新的 Google 試算表 → 擴充功能 → Apps Script，把這整份貼上、存檔。
 * 2. 部署 → 新增部署作業 → 類型選「網頁應用程式」
 *    執行身分：我；誰可以存取：所有人 → 部署，複製 /exec 結尾的網址。
 * 3. 把網址貼到 index.html 的 CONFIG.ENDPOINT。
 *
 * 會自動建立三個分頁：
 *  - 訂單：一筆訂單一列（對帳用）
 *  - 明細：一個顏色一列（方便篩選）
 *  - 訂貨統計：每個尺寸＋顏色加總，直接拿去跟韓國下單
 */

const ORDER_HEAD = ["下單時間","訂單編號","姓名","手機","宅配地址","IG","品項","S 號數量","M 號數量","蓋子數量","商品金額","運費","應付金額","缺貨處理","備註","匯款狀態"];
const ITEM_HEAD  = ["訂單編號","下單時間","類別","尺寸","顏色","數量","單價","小計"];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const orders = sheet_(ss, "訂單", ORDER_HEAD);
    const items  = sheet_(ss, "明細", ITEM_HEAD);
    tally_(ss);

    const now = new Date();
    orders.appendRow([
      now, d.orderId, d.name, "'" + d.phone, d.address, "@" + d.ig, d.summary,
      d.countS, d.countM, d.countLid, d.subtotal, d.shipping, d.total, d.oos || "", d.note || "", "未匯款"
    ]);
    const rows = (d.items || []).map(i => [d.orderId, now, i.kind, i.size, i.color, i.qty, i.unit, i.sum]);
    if (rows.length) items.getRange(items.getLastRow() + 1, 1, rows.length, ITEM_HEAD.length).setValues(rows);

    return json_({ ok: true, orderId: d.orderId });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function doGet() { return json_({ ok: true, msg: "AYKASA order endpoint" }); }

function sheet_(ss, name, head) {
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(head);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, head.length).setFontWeight("bold");
  }
  return sh;
}

function tally_(ss) {
  if (ss.getSheetByName("訂貨統計")) return;
  const sh = ss.insertSheet("訂貨統計");
  sh.getRange("A1").setFormula(
    "=QUERY('明細'!A:H,\"select C, D, E, sum(F) where A is not null group by C, D, E order by C, D, E label C '類別', D '尺寸', E '顏色', sum(F) '總數'\",1)"
  );
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

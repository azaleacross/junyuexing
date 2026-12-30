/**
 * 郡月行燕窩｜一頁式銷售頁 自動收單後端 (Google Sheets + Apps Script Web App)
 *
 * 部署步驟（建議使用公司專屬 Gmail 帳號操作）：
 * 1. 新建一份 Google 試算表，命名為「郡月行｜30 日月配訂單總表」
 * 2. 點選上方選單「擴充功能」＞「Apps Script」
 * 3. 刪除預設程式碼，將本檔案全部貼上並儲存（Ctrl+S）
 * 4. 點選右上角「部署」＞「新增部署作業」＞ 類型選「網頁應用程式」
 *    - 執行身分：我
 *    - 誰可以存取：所有人
 * 5. 按「部署」完成授權後，複製產生的「網頁應用程式網址」
 * 6. 貼入 index.html 內的 APPS_SCRIPT_URL 變數中，即完成免費雲端資料庫串接！
 */

// 若希望收到新訂單 Email 通知，請填入收件信箱（留空則僅寫入試算表）
var NOTIFY_EMAIL = '';

function doPost(e) {
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();

    if (sheet.getLastRow() === 0) {
      sheet.appendRow([
        '下單時間',
        '訂購方案',
        '組數',
        '總金額 (NT$)',
        '配送方式',
        '希望首次到貨日',
        '收貨時段',
        '第二次配送備註',
        '收件人姓名',
        '聯絡手機',
        '收件地址',
        'LINE 名稱/ID',
        '付款狀態',
        '匯款後五碼',
        '其他備註',
        '內部對帳狀態'
      ]);
      sheet.getRange(1, 1, 1, 16).setFontWeight('bold').setBackground('#F2EBE0');
    }

    var data = JSON.parse(e.postData.contents);
    sheet.appendRow([
      data.timestamp || new Date().toLocaleString('zh-TW', { hour12: false }),
      data.planLabel || '',
      data.qty || 1,
      data.totalAmount || 0,
      data.shipMode || '',
      data.firstDate || '',
      data.timeSlot || '',
      data.secondDateNote || '',
      data.customerName || '',
      "'" + (data.customerPhone || ''),
      data.customerAddress || '',
      data.lineName || '',
      data.paymentStatus || '',
      "'" + (data.lastFiveDigits || ''),
      data.remarks || '',
      '待對帳'
    ]);

    if (NOTIFY_EMAIL) {
      var subject = '【郡月行新訂單】' + (data.customerName || '') + '｜' + (data.planLabel || '') + ' NT$' + (data.totalAmount || '');
      var body =
        '收到一筆新的 30 日月配預約單：\n\n' +
        '訂購方案：' + data.planLabel + ' × ' + data.qty + ' 組\n' +
        '總金額：NT$ ' + data.totalAmount + '\n' +
        '配送方式：' + data.shipMode + '\n' +
        '首次到貨：' + data.firstDate + '（' + data.timeSlot + '）\n' +
        '收件人：' + data.customerName + '｜' + data.customerPhone + '\n' +
        '收件地址：' + data.customerAddress + '\n' +
        'LINE 名稱/ID：' + data.lineName + '\n' +
        '付款狀態：' + data.paymentStatus + '\n' +
        '匯款後五碼：' + data.lastFiveDigits + '\n' +
        '備註：' + data.remarks;
      MailApp.sendEmail(NOTIFY_EMAIL, subject, body);
    }

    return ContentService
      .createTextOutput(JSON.stringify({ status: 'ok' }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'error', message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

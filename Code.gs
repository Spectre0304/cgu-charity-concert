const INVENTORY_SHEET = "剩餘數量";
const SUMMARY_SHEET = "管理總表";

// 0622 更新：R區不開放售票；B4 恢復售票。各區可售座位數均已扣除 2 席。
const SALEABLE_SEATS = {
  A1: 22, A2: 20, A3: 20, A4: 22,
  B1: 35, B2: 29, B3: 29, B4: 30, B5: 29, B6: 29, B7: 35,
  C1: 68, C2: 78, C3: 78, C4: 82, C5: 78, C6: 78, C7: 68
};

const ZONES = Object.keys(SALEABLE_SEATS);

const PRICE = {
  A: 1000,
  B: 600,
  C: 400
};

const SUMMARY_HEADERS = [
  "時間",
  "姓名/單位",
  "電話",
  "電子郵件",
  "捐款者身分",
  "推薦人姓名/系所",
  "收據抬頭名稱",
  "公開徵信",
  "收據寄送方式",
  "收據寄送地址",
  "身份證字號",
  "購買票券",
  "付款方式",
  "信用卡末4碼",
  "匯款帳號末5碼",
  "票券總價",
  "實際付款金額",
  "付款狀態",
  "取消日期",
  "庫存已回補",
  "無障礙座位需求",
  "免票兒童同行",
  "備註",
  "校內捐款者所屬單位"
];

function doGet() {
  return HtmlService
    .createHtmlOutputFromFile("Index")
    .setTitle("長庚大學音樂會捐款暨索票系統")
    .addMetaTag("viewport", "width=device-width, initial-scale=1.0")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getInventorySheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(INVENTORY_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(INVENTORY_SHEET);
    setupConcertInventoryV10();
  }
  return sheet;
}

function getSummarySheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SUMMARY_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(SUMMARY_SHEET);
    setupConcertSummaryHeadersV10();
  } else {
    ensureSummaryHeaders0622_(sheet);
  }
  return sheet;
}

function ensureSummaryHeaders0622_(sheet) {
  const lastColumn = Math.max(sheet.getLastColumn(), 1);
  const headers = sheet.getRange(1, 1, 1, lastColumn).getValues()[0].map(value => String(value || "").trim());

  // New summary sheet or a sheet with no headers.
  if (!headers[0]) {
    sheet.getRange(1, 1, 1, SUMMARY_HEADERS.length).setValues([SUMMARY_HEADERS]);
    return;
  }

  // Update the renamed recommendation column without touching data rows.
  if (headers[5] === "推薦人") sheet.getRange(1, 6).setValue("推薦人姓名/系所");

  // Insert the accessibility column immediately before Notes so existing notes keep their value.
  const currentHeaders = sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), 1)).getValues()[0]
    .map(value => String(value || "").trim());
  if (currentHeaders.indexOf("無障礙座位需求") === -1) {
    const notesIndex = currentHeaders.indexOf("備註");
    if (notesIndex >= 0) {
      const insertAt = notesIndex + 1;
      sheet.insertColumnBefore(insertAt);
      sheet.getRange(1, insertAt).setValue("無障礙座位需求");
    } else {
      sheet.getRange(1, currentHeaders.length + 1).setValue("無障礙座位需求");
      sheet.getRange(1, currentHeaders.length + 2).setValue("備註");
    }
  }

  // Insert the free-child column immediately before Notes (after 無障礙座位需求) so
  // existing notes keep their value.
  const headersAfterAccessibility = sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), 1)).getValues()[0]
    .map(value => String(value || "").trim());
  if (headersAfterAccessibility.indexOf("免票兒童同行") === -1) {
    const notesIndex2 = headersAfterAccessibility.indexOf("備註");
    if (notesIndex2 >= 0) {
      const insertAt2 = notesIndex2 + 1;
      sheet.insertColumnBefore(insertAt2);
      sheet.getRange(1, insertAt2).setValue("免票兒童同行");
    } else {
      sheet.getRange(1, headersAfterAccessibility.length + 1).setValue("免票兒童同行");
    }
  }

  // Append the internal-unit column at the very end so existing fixed column
  // indices used elsewhere (e.g. onEdit) are never shifted.
  const latestHeaders = sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), 1)).getValues()[0]
    .map(value => String(value || "").trim());
  if (latestHeaders.indexOf("校內捐款者所屬單位") === -1) {
    sheet.getRange(1, latestHeaders.length + 1).setValue("校內捐款者所屬單位");
  }
}

// B4 was previously excluded from sale. Restore its 30 sellable seats once only.
function restoreB4ForSale0622_(sheet) {
  const key = "CONCERT_B4_RESTORED_0622";
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty(key) === "done") return;

  const data = sheet.getDataRange().getValues();
  let b4Row = 0;
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0] || "").trim() === "B4") {
      b4Row = i + 1;
      break;
    }
  }

  if (b4Row) {
    sheet.getRange(b4Row, 2).setValue(SALEABLE_SEATS.B4);
  } else {
    sheet.appendRow(["B4", SALEABLE_SEATS.B4]);
  }

  props.setProperty(key, "done");
}

// 可手動執行一次：重設音樂會庫存為 0622 更新版可售席次（含 B4）。
function setupConcertInventoryV10() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(INVENTORY_SHEET);
  if (!sheet) sheet = ss.insertSheet(INVENTORY_SHEET);

  const values = [["區域", "剩餘數量"]];
  ZONES.forEach(zone => values.push([zone, SALEABLE_SEATS[zone]]));

  sheet.clearContents();
  sheet.getRange(1, 1, values.length, 2).setValues(values);
}

// 可手動執行一次：建立／更新管理總表欄位順序。
function setupConcertSummaryHeadersV10() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SUMMARY_SHEET);
  if (!sheet) sheet = ss.insertSheet(SUMMARY_SHEET);
  sheet.getRange(1, 1, 1, SUMMARY_HEADERS.length).setValues([SUMMARY_HEADERS]);
}

// 可手動執行一次：初始化／同步 0622 庫存與管理總表欄位。
function setupConcert0622() {
  setupConcertInventoryV10();
  setupConcertSummaryHeadersV10();
  PropertiesService.getScriptProperties().setProperty("CONCERT_B4_RESTORED_0622", "done");
}

// 保留舊函式名稱，避免既有操作或書籤失效。
function setupConcertV10() {
  setupConcert0622();
}

function getInventory() {
  const sheet = getInventorySheet_();
  restoreB4ForSale0622_(sheet);
  const data = sheet.getDataRange().getValues();
  const stockMap = {};
  const rowMap = {};

  for (let i = 1; i < data.length; i++) {
    const zone = String(data[i][0] || "").trim();
    if (!zone) continue;
    stockMap[zone] = Number(data[i][1]) || 0;
    rowMap[zone] = i + 1;
  }

  // 若庫存表仍是舊版座位數，會自動上限修正；B4 已恢復列入前台。
  ZONES.forEach(zone => {
    const max = SALEABLE_SEATS[zone];
    if (stockMap[zone] === undefined) {
      sheet.appendRow([zone, max]);
      stockMap[zone] = max;
    } else if (stockMap[zone] > max) {
      sheet.getRange(rowMap[zone], 2).setValue(max);
      stockMap[zone] = max;
    }
  });

  return ZONES.map(zone => ({
    zone: zone,
    stock: Number(stockMap[zone] || 0),
    price: PRICE[zone.substring(0, 1)] || 0
  }));
}

function submitOrder(data) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const inventorySheet = getInventorySheet_();
    restoreB4ForSale0622_(inventorySheet);
    const summarySheet = getSummarySheet_();
    const inventoryData = inventorySheet.getDataRange().getValues();

    const stockMap = {};
    const rowMap = {};

    for (let i = 1; i < inventoryData.length; i++) {
      const zone = String(inventoryData[i][0] || "").trim();
      if (!zone) continue;
      stockMap[zone] = Number(inventoryData[i][1]) || 0;
      rowMap[zone] = i + 1;
    }

    const tickets = data.tickets || {};
    const ticketList = [];
    const needMap = {};
    let ticketTotal = 0;

    ZONES.forEach(zone => {
      const count = Number(tickets[zone] || 0);
      if (count > 0) {
        if (count > 10) throw new Error(zone + " 單次最多可選 10 張。");
        if (count > Number(stockMap[zone] || 0)) throw new Error(zone + " 庫存不足，請重新整理頁面後再試。 ");

        const area = zone.substring(0, 1);
        const price = PRICE[area] || 0;
        ticketList.push(zone + "×" + count + "張");
        ticketTotal += price * count;
        needMap[zone] = count;
      }
    });

    if (ticketList.length === 0) throw new Error("請至少選擇一張票券。");

    const paymentMethod = String(data.paymentMethod || "").trim();
    const paymentAmount = Number(data.paymentAmount || 0);

    if (!paymentMethod) throw new Error("請選擇付款方式。");
    if (paymentAmount < ticketTotal) throw new Error("實際付款金額不得低於票券總價。");

    for (const zone in needMap) {
      const current = Number(stockMap[zone] || 0);
      inventorySheet.getRange(rowMap[zone], 2).setValue(current - needMap[zone]);
    }

    const paymentStatus = "待確認";
    const ticketText = ticketList.join("、");
    const accessibilityNeed = String(data.accessibilityNeed || "否").trim() || "否";
    const freeChild = String(data.freeChild || "無").trim() || "無";

    const row = [
      new Date(),                 // 時間
      data.name || "",            // 姓名/單位
      data.phone || "",           // 電話
      data.email || "",           // 電子郵件
      data.identity || "",        // 捐款者身分
      data.referrer || "",        // 推薦人
      data.receiptTitle || "",    // 收據抬頭名稱
      data.publicCredit || "",    // 公開徵信
      data.receiptMethod || "",   // 收據寄送方式
      data.receiptAddress || "",  // 收據寄送地址
      data.idNumber || "",        // 身份證字號
      ticketText,                  // 購買票券
      paymentMethod,               // 付款方式
      data.cardLast4 || "",       // 信用卡末4碼
      data.transferLast5 || "",   // 匯款帳號末5碼
      ticketTotal,                 // 票券總價
      paymentAmount,               // 實際付款金額
      paymentStatus,               // 付款狀態
      "",                          // 取消日期
      "",                          // 庫存已回補
      accessibilityNeed,            // 無障礙座位需求
      freeChild,                    // 免票兒童同行
      "",                           // 備註
      data.internalUnit || ""      // 校內捐款者所屬單位
    ];

    summarySheet.appendRow(row);

    return {
      success: true,
      tickets: ticketText,
      ticketTotal: ticketTotal,
      paymentAmount: paymentAmount,
      paymentMethod: paymentMethod,
      paymentStatus: paymentStatus,
      accessibilityNeed: accessibilityNeed,
      freeChild: freeChild
    };

  } finally {
    lock.releaseLock();
  }
}

function onEdit(e) {
  if (!e || !e.range) return;

  const sheet = e.range.getSheet();
  if (sheet.getName() !== SUMMARY_SHEET) return;

  const row = e.range.getRow();
  const col = e.range.getColumn();

  // R欄 = 付款狀態
  if (col !== 18) return;

  const status = String(e.range.getValue()).trim();
  if (status !== "已取消") return;

  // T欄 = 庫存已回補
  const refunded = String(sheet.getRange(row, 20).getValue()).trim();
  if (refunded === "是") return;

  // L欄 = 購買票券
  const ticketText = String(sheet.getRange(row, 12).getValue() || "");
  if (!ticketText) return;

  const inventorySheet = getInventorySheet_();
  const inventoryData = inventorySheet.getDataRange().getValues();
  const rowMap = {};

  for (let i = 1; i < inventoryData.length; i++) {
    const zone = String(inventoryData[i][0] || "").trim();
    if (zone) rowMap[zone] = i + 1;
  }

  String(ticketText).split("、").forEach(ticket => {
    const match = ticket.match(/(A\d|B\d|C\d)×(\d+)張?/);
    if (!match) return;

    const zone = match[1];
    const count = Number(match[2]) || 0;
    const inventoryRow = rowMap[zone];
    if (!inventoryRow || count <= 0) return;

    const current = Number(inventorySheet.getRange(inventoryRow, 2).getValue()) || 0;
    const max = SALEABLE_SEATS[zone] || 999999;
    inventorySheet.getRange(inventoryRow, 2).setValue(Math.min(current + count, max));
  });

  // S欄 = 取消日期
  sheet.getRange(row, 19).setValue(new Date());

  // T欄 = 庫存已回補
  sheet.getRange(row, 20).setValue("是");
}

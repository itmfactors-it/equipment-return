/**
 * ระบบคืนอุปกรณ์ — Google Apps Script backend
 * ----------------------------------------------------
 * วิธีติดตั้ง (สรุปสั้นๆ — รายละเอียดเต็มอยู่ใน README.md)
 * 1. สร้าง Google Sheet ใหม่ 1 ไฟล์ (ไฟล์เดียว ไม่ต้องสร้าง sheet ย่อยเอง สคริปต์จะสร้างให้)
 * 2. เปิด Extensions > Apps Script แล้ววางไฟล์นี้ทับไฟล์ Code.gs เริ่มต้น
 * 3. รันฟังก์ชัน setupInitialItems() หนึ่งครั้ง (เพื่อสร้างชีต Items และใส่รายการอุปกรณ์เริ่มต้น)
 * 4. ตั้งค่า Script Properties: LINE_CHANNEL_ACCESS_TOKEN และ LINE_TARGET_ID
 *    (Project Settings > Script Properties)
 * 5. Deploy > New deployment > Web app
 *      - Execute as: Me
 *      - Who has access: Anyone
 * 6. คัดลอก Web app URL ไปใส่ใน CONFIG.SCRIPT_URL ของไฟล์ index.html
 */

const SHEET_ITEMS = "Items";
const SHEET_RETURNS = "Returns";

/* ============================== ROUTER ============================== */

function doGet(e) {
  try {
    const action = e.parameter.action;
    if (action === "getItems") {
      return jsonResponse(getItemsGrouped());
    }
    return jsonResponse({ error: "unknown action" });
  } catch (err) {
    return jsonResponse({ error: String(err) });
  }
}

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);

    if (data.action === "addItem") {
      addItem(data.category, data.item, data.unit);
      return jsonResponse({ success: true });
    }

    if (data.action === "submitReturn") {
      submitReturn(data.team, data.returnedBy, data.notes, data.items);
      return jsonResponse({ success: true });
    }

    return jsonResponse({ error: "unknown action" });
  } catch (err) {
    return jsonResponse({ error: String(err) });
  }
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/* ============================== SHEET HELPERS ============================== */

function getSheet(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    if (name === SHEET_ITEMS) {
      sheet.appendRow(["Category", "Item", "Unit"]);
    } else if (name === SHEET_RETURNS) {
      sheet.appendRow(["Timestamp", "Category", "Item", "Unit", "Quantity", "Team", "ReturnedBy", "Notes"]);
    }
  }
  return sheet;
}

function getItemsGrouped() {
  const sheet = getSheet(SHEET_ITEMS);
  const data = sheet.getDataRange().getValues();
  const result = {};
  for (let i = 1; i < data.length; i++) {
    const [category, item, unit] = data[i];
    if (!category || !item) continue;
    if (!result[category]) result[category] = [];
    result[category].push({ item: item, unit: unit });
  }
  return result;
}

function addItem(category, item, unit) {
  if (!category || !item) throw new Error("category และ item ห้ามว่าง");
  const sheet = getSheet(SHEET_ITEMS);
  sheet.appendRow([category, item, unit || "ชิ้น"]);
}

function submitReturn(team, returnedBy, notes, itemList) {
  if (!itemList || itemList.length === 0) throw new Error("ไม่มีรายการอุปกรณ์ที่คืน");
  if (!team) throw new Error("ไม่ได้ระบุทีมที่คืน");
  const sheet = getSheet(SHEET_RETURNS);
  const timestamp = new Date();
  itemList.forEach(function (it) {
    sheet.appendRow([timestamp, it.category, it.item, it.unit, it.qty, team, returnedBy || "", notes || ""]);
  });
  sendLineNotification(team, returnedBy, notes, itemList);
}

/* ============================== LINE MESSAGING API ==============================
 * LINE Notify ถูกยกเลิกไปแล้วตั้งแต่ 31 มี.ค. 2025 จึงใช้ LINE Messaging API (push message)
 * แทน โดยต้องสร้าง LINE Official Account + Messaging API Channel แล้วนำ
 * Channel access token และ userId/groupId ปลายทางมาใส่ใน Script Properties
 * (ดูขั้นตอนละเอียดใน README.md)
 * ================================================================================ */

function sendLineNotification(team, returnedBy, notes, itemList) {
  const props = PropertiesService.getScriptProperties();
  const token = props.getProperty("LINE_CHANNEL_ACCESS_TOKEN");
  const targetId = props.getProperty("LINE_TARGET_ID");
  if (!token || !targetId) {
    console.log("ยังไม่ได้ตั้งค่า LINE_CHANNEL_ACCESS_TOKEN / LINE_TARGET_ID ข้ามการแจ้งเตือน");
    return;
  }

  const lines = itemList.map(function (it) {
    return "• " + it.item + " x " + it.qty + " " + it.unit;
  }).join("\n");

  const message =
    "📦 มีการคืนอุปกรณ์ใหม่\n" +
    "ทีม: " + (team || "-") + "\n" +
    "ผู้คืน: " + (returnedBy || "-") + "\n" +
    "รายการ:\n" + lines +
    (notes ? ("\nรายละเอียดเพิ่มเติม: " + notes) : "");

  const url = "https://api.line.me/v2/bot/message/push";
  const payload = {
    to: targetId,
    messages: [{ type: "text", text: message }]
  };
  const options = {
    method: "post",
    contentType: "application/json",
    headers: { Authorization: "Bearer " + token },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  };

  const resp = UrlFetchApp.fetch(url, options);
  if (resp.getResponseCode() >= 300) {
    console.error("LINE push failed: " + resp.getContentText());
  }
}

/* ============================== SETUP: รายการอุปกรณ์เริ่มต้น ==============================
 * รันฟังก์ชันนี้ครั้งเดียวจาก Apps Script editor (เลือกฟังก์ชัน setupInitialItems แล้วกด Run)
 * เพื่อสร้างชีต Items และใส่รายการอุปกรณ์เริ่มต้นทั้งหมดตามที่กำหนดไว้
 * รันซ้ำได้ปลอดภัย — จะล้างชีต Items เดิมแล้วใส่ใหม่ทั้งหมด
 * ============================================================================== */

function setupInitialItems() {
  const sheet = getSheet(SHEET_ITEMS);
  sheet.clear();
  sheet.appendRow(["Category", "Item", "Unit"]);

  const rows = [];
  const chem = "ตัวยา & สารเคมี";
  const service = "อุปกรณ์เซอร์วิส";
  const office = "อุปกรณ์ประจำออฟฟิศ";

  const chemItems = [
    ["M Bait","ชิ้น"],["Optigard เจลแมลงสาป","หลอด"],["Recuit ll (ถุง 20 กรัม)","ถุงเล็ก"],
    ["Recuit.HD (ผง 20 กรัม)","ถุงเล็ก"],["Sumipro EW ซูมิโปร","ขวด"],["Terro Bait เหยื่อกำจัดมด","กล่องเล็ก"],
    ["Terro Liquid 470 CC เหยื่อมด","ขวด"],["Terro เหยื่อมด PCO","หลอดใหญ่"],["Trelona Bait","ชิ้น"],
    ["กำมะถัน","ถุงใหญ่"],["เข็ด (เหยื่อหนู)","ชิ้น"],["คลีแร็ต - ถุง 50 เม็ด","ถุงเล็ก"],
    ["คอนโทรซ โรชเจล","ชิ้น"],["เจลกำจัดแมลงสาบ ADVION","หลอด"],["เชนไดร้ท์ สเตดฟาส 8 เอสซี","ขวด"],
    ["ซันเจี่ย (กำจัดปลวกและมด)","ชิ้น"],["ซันเจี่ย (กำจัดแมลง)","ชิ้น"],["ซิเนอร์ฟอส เอสพี","ขวด"],
    ["ซีจ (SIEGE)","หลอด"],["ซีจ (SIEGE)","กล่องเล็ก"],["เซกลีรา เจลกำจัดมดแมลงสาบ","หลอด"],
    ["เซกลีรา เจลกำจัดมดแมลงสาบ","กล่องเล็ก"],["ไซเปอร์แทค 10 เอ็มซี","ขวด"],["โดมิโน 250 ซีซี","ขวด"],
    ["ทรายกำจัดลูกน้ำยุง พาโร่ - ซอง 50 กรัม","ห่อ"],["เทโนปา Tenopa","ขวด"],["เทรโลนา - ถุง 20 กรัม","ถุงเล็ก"],
    ["เทอร์เมคทริค","ขวด"],["ไนแบน-FG","แกลลอน"],["บ้านแมลงสาบ (พรีแม็กซ์ โปร) (แพค 5 ชิ้น)","แพค"],
    ["เบนทาไซด์ 250 อีซี","ขวด"],["เบนทาไซด์ โปร 10","ขวด"],["ไบแทค","ขวด"],["พรีแม็ก 250 อีซี","ขวด"],
    ["ฟิบฟอร์ซ 5 เอสซี","ขวด"],["ฟิปฟอร์ซ","ขวด"],["เฟนโดน่า Fendona","ขวด"],["แมกซ์ฟอร์ซ มด","หลอด"],
    ["แม็กฟอร์จ ฟลีต (มด) - หลอด","หลอด"],["แมกฟอร์ซ 30g แมลงสาบ","หลอด"],["แมกฟอร์ซ 60g แมลงสาบ","หลอดใหญ่"],
    ["แมกฟอร์ซ แมลงสาบ","หลอด"],["ยาซูมิไธออน","ขวด"],["ยาเซนไดร้ท์","ขวด"],["ยาพรีแม็กซ์","ขวด"],
    ["ยาเพสกาด สเปซ","ขวด"],["ยาเพสกาด อัลฟา","ขวด"],["ยาฟิบฟอร์ช (พาวเดอร์)","ถุงเล็ก"],["ยาวาซารี เอสซี","แกลลอน"],
    ["รีครูท โฟล์","หลอด"],["รีครูท โฟล์ (20 กรัม)","ถุงเล็ก"],["รีครูททู (20 กรัม)","ถุงเล็ก"],
    ["รีครูททู (กระดาษ)","ถุงเล็ก"],["รีครูททู (หลอดเปล่า)","หลอด"],["รีครูทเอ็ม","ชิ้น"],["รีครูทเอ็ม","แท่ง"],
    ["เหยื่อ AG (20 กรัม)","ถุงเล็ก"],["เหยื่อ AG (W) - 20 กรัม","ชิ้น"],["เหยื่อ AG Flexpack (20 กรัม)","ถุงเล็ก"],
    ["เหยื่อAG","กล่องเล็ก"],["เหยื่อมด (ผง) Niban","ขวด"],["เหยื่อมด ฟอร์มิกซ์","หลอด"],
    ["เหยื่อหนู (ถุง 100 เม็ด)","ถุงใหญ่"],["เหยื่อหนู (ถุง 50 เม็ด)","ถุงเล็ก"],["อแวนด้า (ยาฆ่าเชื้อโรค)","ขวด"],
    ["ออพทิการ์ดแอนท์ (เจลมด)","หลอด"],["อัลฟ่า-โกลด์","ขวด"],["อาร์ทควัน","ชิ้น"],["อิมิฟอส เอสซี","ขวด"],
    ["เอฟ-โปรนิล","ขวด"],["แอคเทลิค","ขวด"]
  ];

  const serviceItems = [
    ["Controz Lizard กับดักจิ้งจก - แพค 3 ชิ้น","แพค"],["Corring เก่า","ชิ้น"],["Extractor","ชิ้น"],
    ["Extractor เก่า","ชิ้น"],["Fog","ชิ้น"],["Kitchen Cleaner","ขวด"],["Lizard Glue for Trap กาวจิ้งจก","เล่ม"],
    ["Lizard Trap กล่องจิ้งจก","กล่องเล็ก"],["Station - Extractor (เก่า)","ชิ้น"],["Station (เก่า)","ชิ้น"],
    ["Station full set (เก่า)","ชิ้น"],["Station Re.HD","ลัง"],["Station Re.HD","ชิ้น"],["Station ใหม่","ชิ้น"],
    ["Station ใหม่","ลัง"],["Station_corrig (เก่า)","ชิ้น"],["กล่อง AG (เก่า)","ชิ้น"],["กล่อง AG (ติดเหยื่อ)","ชิ้น"],
    ["กล่องดักหนู (กล่องเล็ก)","แพค"],["กล่องดักหนู (ชิ้น)","ชิ้น"],["กล่องดำ (เก่า)","ชิ้น"],["กาวสองหน้า","ลัง"],
    ["กาวสองหน้า","ม้วน"],["แก๊สกระป๋อง","ชิ้น"],["ข้าวสารวรรณภพ - 1 กิโลกรัม","ถุงเล็ก"],["ชุดตรวจ ATK Flowflex","ชิ้น"],
    ["เซอร์เวย์โน๊ต (Survey Note)","แพค"],["เซอร์เวย์โน๊ต (Survey Note)","เล่ม"],["ถาดกาวดักหนู (ใหญ่)","คู่"],
    ["ถาดกาวดักหนู (ใหญ่)","ลัง"],["ถาดกาวหนู (เล็ก)","ลัง"],["ถาดกาวหนู (เล็ก)","คู่"],["ถุงมือ","ชิ้น"],
    ["ผ้าปิดจมูก","ชิ้น"],["ฝา Station - เก่า","ชิ้น"],["ฝา Station - ใหม่","ชิ้น"],["ฝาคลอริ่ง","ชิ้น"],
    ["ฝาคลอริ่ง","ลัง"],["ฝาคลอริ่ง (เก่า)","ชิ้น"],["แมกฟอร์ซ Bait Station แมลงสาป","ชิ้น"],["ไม้เหยื่อ Dows","ชิ้น"],
    ["ไม้เหยื่อ Dows","ลัง"],["ไม้เหยื่อ Dows (ถุง 50 ชิ้น)","ถุงเล็ก"],["ไม้เหยื่อ MFactors","ชิ้น"],
    ["ไม้เหยื่อ MFactors (ถุง 50 ชิ้น)","ถุงเล็ก"],["แลคซีน","ลัง"],["แลคซีน","ม้วน"],["สติ๊กเกอร์ติดกล่อง","ชิ้น"],
    ["สถานีวางเหยื่อ มด/แมลงสาป","ชิ้น"],["ฮ-ข้าวสารวรรณภพ","ชิ้น"],["ฮอย ฮอย (กล่อง)","ชิ้น"],["ฮอย ฮอย (ลัง)","ลัง"]
  ];

  const officeItems = [
    ["กาวสองหน้า(หน้า)service","ม้วน"],["แก้วเก็บความเย็น MFACTORS - สีกรมท่า","ชิ้น"],
    ["แก้วเก็บความเย็น MFACTORS - สีขาว","ชิ้น"],["แก้วเก็บความเย็น MFACTORS - สีเขียว","ชิ้น"],
    ["แก้วเก็บความเย็น MFACTORS - สีเขียวทหาร","ชิ้น"],["แก้วเก็บความเย็น MFACTORS - สีดำ","ชิ้น"],
    ["แก้วเก็บความเย็น MFACTORS - สีเทา","ชิ้น"],["ถุงผ้า MFACTORS สีขาว","ชิ้น"],["ถุงผ้า MFACTORS สีเขียว","ชิ้น"],
    ["ถุงมือยาง","กล่องเล็ก"]
  ];

  chemItems.forEach(function (r) { rows.push([chem, r[0], r[1]]); });
  serviceItems.forEach(function (r) { rows.push([service, r[0], r[1]]); });
  officeItems.forEach(function (r) { rows.push([office, r[0], r[1]]); });

  const target = sheet.getRange(2, 1, rows.length, 3);
  target.setValues(rows);
}

/* ============================== ทดสอบการแจ้งเตือน LINE ==============================
 * รันฟังก์ชันนี้จาก Apps Script editor เพื่อทดสอบว่าตั้งค่า LINE ถูกต้องหรือไม่
 * ============================================================================== */
function testLineNotification() {
  sendLineNotification("โซน 7", "ทดสอบระบบ", "นี่คือข้อความทดสอบ", [
    { category: "ตัวยา & สารเคมี", item: "Optigard เจลแมลงสาป", unit: "หลอด", qty: 2 }
  ]);
}

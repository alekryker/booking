/**
 * หลังบ้านของระบบจองโต๊ะ: เข้าสู่ระบบ, ดูรายการ, ยกเลิก, ส่งสรุปเข้า Telegram
 *
 * ติดตั้ง
 * 1. เพิ่มไฟล์นี้ในโปรเจกต์ Apps Script เดิม
 * 2. ใส่สองบรรทัดนี้เป็นบรรทัดแรกในฟังก์ชัน doGet(e) เดิม
 *      const adminResult = handleAdmin_(e);
 *      if (adminResult) return adminResult;
 * 3. Project Settings > Script Properties
 *      ADMIN_PASS, TELEGRAM_TOKEN, TELEGRAM_CHAT_ID
 *      (SPREADSHEET_ID ด้วย ถ้าสคริปต์ไม่ได้สร้างจากใน Google Sheet)
 * 4. เลือกฟังก์ชัน checkAdminSetup แล้วกด Run เพื่ออนุญาตสิทธิ์และตรวจการตั้งค่า
 * 5. Deploy > Manage deployments > Edit > New version
 *
 * ห้ามใส่รหัสผ่านหรือ token ลงในไฟล์นี้
 */

// เว้นว่างไว้เพื่อให้หาเอง ถ้าหาไม่เจอค่อยใส่ชื่อชีตและชื่อหัวคอลัมน์
const ADMIN_CONFIG = {
  SHEET_NAME: "",
  COLUMNS: { date: "", table: "", name: "", slay: "", phone: "" }
};

const ADMIN_HEADERS = {
  date: ["วันที่จอง", "date", "booking date", "วันที่"],
  table: ["หมายเลขโต๊ะ", "เลขโต๊ะ", "โต๊ะ", "table"],
  name: ["ชื่อผู้จอง", "ชื่อ", "name"],
  slay: ["จำนวนคน", "จำนวน", "slay"],
  phone: ["เบอร์โทร", "เบอร์โทรศัพท์", "เบอร์", "โทร", "phone"]
};

const ADMIN_CANCEL_SHEET = "รายการยกเลิก";
const ADMIN_SESSION_SECONDS = 6 * 60 * 60;
const ADMIN_MAX_FAILS = 8;

function handleAdmin_(e) {
  const p = (e && e.parameter) || {};
  const actions = {
    adminLogin: adminLogin_,
    adminList: adminList_,
    adminCancel: adminCancel_,
    adminTelegram: adminTelegram_
  };
  if (!Object.prototype.hasOwnProperty.call(actions, p.action)) return null;

  let result;
  try {
    if (p.action !== "adminLogin") requireAdmin_(p.token);
    result = Object.assign({ status: "success" }, actions[p.action](p));
  } catch (error) {
    result = { status: "error", code: error.adminCode || "", message: error.message };
  }

  const json = JSON.stringify(result);
  if (/^[A-Za-z_$][\w$]*$/.test(p.callback || "")) {
    return ContentService.createTextOutput(p.callback + "(" + json + ")")
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}

function adminLogin_(p) {
  const expected = adminProp_("ADMIN_PASS");
  if (!expected) throw new Error("ยังไม่ได้ตั้ง ADMIN_PASS ใน Script Properties");

  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get("admin_fails") || 0);
  if (fails >= ADMIN_MAX_FAILS) throw new Error("ใส่รหัสผิดหลายครั้ง กรุณารอ 10 นาที");

  if (String(p.pass || "") !== expected) {
    cache.put("admin_fails", String(fails + 1), 600);
    throw new Error("รหัสผ่านไม่ถูกต้อง");
  }

  cache.remove("admin_fails");
  const token = Utilities.getUuid() + Utilities.getUuid();
  cache.put("admin_" + token, "1", ADMIN_SESSION_SECONDS);
  return { token: token };
}

function requireAdmin_(token) {
  if (token && CacheService.getScriptCache().get("admin_" + token) === "1") return;
  const error = new Error("หมดเวลาใช้งาน กรุณาเข้าหลังบ้านใหม่");
  error.adminCode = "auth";
  throw error;
}

function adminList_(p) {
  return { bookings: bookingsOn_(p.date).items.map(publicBooking_) };
}

function adminCancel_(p) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const data = bookingsOn_(p.date);
    const item = data.items.find(function (b) {
      return b.table === adminTable_(p.table) && b.ref === p.ref;
    });
    if (!item) throw new Error("รายการนี้เปลี่ยนไปแล้ว กรุณาโหลดใหม่");

    // เก็บสำเนาไว้ก่อนลบ เพื่อให้ย้อนดูได้
    const book = data.sheet.getParent();
    let log = book.getSheetByName(ADMIN_CANCEL_SHEET);
    if (!log) {
      log = book.insertSheet(ADMIN_CANCEL_SHEET);
      log.appendRow(["ยกเลิกเมื่อ"].concat(data.header));
    }
    log.appendRow([new Date()].concat(item.values.map(adminSafeCell_)));
    data.sheet.deleteRow(item.row);
    SpreadsheetApp.flush();
    return { table: item.table };
  } finally {
    lock.releaseLock();
  }
}

function adminTelegram_(p) {
  const items = bookingsOn_(p.date).items;
  sendTelegram_(summaryText_(p.date, items));
  return { count: items.length };
}

/** ตั้ง Trigger รายวันให้ฟังก์ชันนี้ได้ ถ้าต้องการให้ส่งสรุปอัตโนมัติ */
function sendTodaySummary() {
  const today = Utilities.formatDate(new Date(), "Asia/Bangkok", "yyyy-MM-dd");
  sendTelegram_(summaryText_(today, bookingsOn_(today).items));
}

/** กด Run ครั้งแรกเพื่ออนุญาตสิทธิ์ ตรวจว่าหาชีตเจอ และส่งข้อความทดสอบ */
function checkAdminSetup() {
  if (!adminProp_("ADMIN_PASS")) throw new Error("ยังไม่ได้ตั้ง ADMIN_PASS");
  const found = findBookingSheet_();
  sendTelegram_("เชื่อมต่อระบบจองโต๊ะแล้ว");
  Logger.log("พร้อมใช้งาน ชีต: " + found.sheet.getName());
}

function summaryText_(date, items) {
  const parts = date.split("-");
  const lines = ["สรุปการจอง " + Number(parts[2]) + "/" + Number(parts[1]) + "/" + (Number(parts[0]) + 543)];
  if (!items.length) return lines.concat("ยังไม่มีการจอง").join("\n");

  let guests = 0;
  let unknown = 0;
  items.forEach(function (b) {
    const n = parseInt(b.slay, 10);
    if (n > 0) guests += n; else unknown++;
  });
  lines.push("จองแล้ว " + items.length + " โต๊ะ รวม " + guests + " คน" +
    (unknown ? " (ไม่ระบุจำนวน " + unknown + " โต๊ะ)" : ""), "");
  items.forEach(function (b) {
    const detail = [b.name, parseInt(b.slay, 10) > 0 ? parseInt(b.slay, 10) + " คน" : "", b.phone];
    lines.push(b.table + "  " + detail.filter(function (v) { return v && v !== "-"; }).join(" | "));
  });
  return lines.join("\n");
}

function sendTelegram_(text) {
  const token = adminProp_("TELEGRAM_TOKEN");
  const chatId = adminProp_("TELEGRAM_CHAT_ID");
  if (!token || !chatId) throw new Error("ยังไม่ได้ตั้ง TELEGRAM_TOKEN หรือ TELEGRAM_CHAT_ID");

  // Telegram จำกัดข้อความละ 4096 ตัวอักษร
  const chunks = [""];
  text.split("\n").forEach(function (line) {
    const last = chunks.length - 1;
    if ((chunks[last] + line).length > 3800) chunks.push(line.slice(0, 3800) + "\n");
    else chunks[last] += line + "\n";
  });

  chunks.forEach(function (chunk) {
    let response;
    try {
      response = UrlFetchApp.fetch("https://api.telegram.org/bot" + token + "/sendMessage", {
        method: "post",
        contentType: "application/json",
        payload: JSON.stringify({ chat_id: chatId, text: chunk }),
        muteHttpExceptions: true
      });
    } catch (error) {
      // ข้อความ error เดิมอาจมี URL ที่มี token อยู่ จึงไม่ส่งต่อ
      throw new Error("เชื่อมต่อ Telegram ไม่ได้");
    }
    if (response.getResponseCode() !== 200) {
      let reason = "";
      try { reason = JSON.parse(response.getContentText()).description; } catch (ignore) {}
      throw new Error("ส่ง Telegram ไม่สำเร็จ: " + (reason || response.getResponseCode()));
    }
  });
}

function bookingsOn_(date) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date || "")) throw new Error("วันที่ไม่ถูกต้อง");

  const found = findBookingSheet_();
  const range = found.sheet.getDataRange();
  const values = range.getValues();
  const shown = range.getDisplayValues();
  const zone = found.sheet.getParent().getSpreadsheetTimeZone();
  const c = found.columns;
  const items = [];

  for (let i = 1; i < values.length; i++) {
    const table = adminTable_(shown[i][c.table]);
    if (!table || adminDate_(values[i][c.date], zone) !== date) continue;
    items.push({
      row: i + 1,
      values: values[i],
      table: table,
      name: shown[i][c.name],
      slay: shown[i][c.slay],
      phone: shown[i][c.phone],
      ref: adminHash_(shown[i].join("\u0001"))
    });
  }

  items.sort(function (a, b) {
    return a.table.charAt(0).localeCompare(b.table.charAt(0)) ||
      Number(a.table.replace(/\D/g, "")) - Number(b.table.replace(/\D/g, ""));
  });
  return { sheet: found.sheet, header: values[0], items: items };
}

function findBookingSheet_() {
  const id = adminProp_("SPREADSHEET_ID");
  const book = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
  if (!book) throw new Error("ไม่พบ Google Sheet กรุณาตั้ง SPREADSHEET_ID");

  const seen = [];
  const matches = [];
  book.getSheets().forEach(function (sheet) {
    const name = sheet.getName();
    if (name === ADMIN_CANCEL_SHEET || !sheet.getLastColumn()) return;
    if (ADMIN_CONFIG.SHEET_NAME && name !== ADMIN_CONFIG.SHEET_NAME) return;

    const header = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getDisplayValues()[0]
      .map(function (v) { return String(v).trim().toLowerCase(); });
    seen.push(name + " [" + header.join(", ") + "]");

    const columns = {};
    const complete = Object.keys(ADMIN_HEADERS).every(function (key) {
      const custom = ADMIN_CONFIG.COLUMNS[key];
      const names = custom ? [custom.trim().toLowerCase()] : ADMIN_HEADERS[key];
      const hit = names.find(function (n) { return header.indexOf(n) !== -1; });
      columns[key] = hit === undefined ? -1 : header.indexOf(hit);
      return hit !== undefined;
    });
    if (complete) matches.push({ sheet: sheet, columns: columns });
  });

  // ไม่เดา เพราะถ้าเลือกผิดชีตจะลบข้อมูลผิด
  if (matches.length !== 1) {
    throw new Error((matches.length ? "พบชีตการจองมากกว่าหนึ่งชีต" : "หาคอลัมน์การจองไม่ครบ") +
      " กรุณาตั้ง ADMIN_CONFIG ชีตที่พบ: " + seen.join(" / "));
  }
  return matches[0];
}

function adminDate_(value, zone) {
  if (Object.prototype.toString.call(value) === "[object Date]") {
    return Utilities.formatDate(value, zone, "yyyy-MM-dd");
  }
  const text = String(value).trim();
  let m = text.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (!m) {
    m = text.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/); // วัน/เดือน/ปี
    if (m) m = [m[0], m[3], m[2], m[1]];
  }
  if (!m) return "";
  const year = Number(m[1]) > 2400 ? Number(m[1]) - 543 : Number(m[1]);
  return year + "-" + ("0" + m[2]).slice(-2) + "-" + ("0" + m[3]).slice(-2);
}

function adminTable_(value) { return String(value || "").trim().toUpperCase(); }

function adminProp_(key) {
  return (PropertiesService.getScriptProperties().getProperty(key) || "").trim();
}

function adminSafeCell_(value) {
  return typeof value === "string" && /^[=+\-@]./.test(value) ? "'" + value : value;
}

function adminHash_(text) {
  return Utilities.base64EncodeWebSafe(
    Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, text, Utilities.Charset.UTF_8));
}

function publicBooking_(b) {
  return { table: b.table, name: b.name, slay: b.slay, phone: b.phone, ref: b.ref };
}

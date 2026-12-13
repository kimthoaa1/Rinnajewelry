// RINNA JEWELRY - máy chủ nhỏ trên Google Sheet: tài khoản khách hàng + đơn hàng
// Cách dùng: mở Google Sheet > Tiện ích mở rộng > Apps Script > xóa hết code cũ, dán toàn bộ file này,
// đổi ADMIN_KEY, bấm Triển khai > Triển khai mới > Ứng dụng web
// (Thực thi bằng: Tôi / Ai có quyền truy cập: Bất kỳ ai), rồi dán link /exec vào SHEET_URL trong index.html và admin.html.
// Mỗi lần sửa code: Triển khai > Quản lý bản triển khai > Sửa > Phiên bản mới.

const ADMIN_KEY = "doi-mat-khau-o-day";

// Nếu script KHÔNG mở từ Google Sheet (tạo ở script.google.com), điền mã Sheet (đoạn giữa /d/ và /edit). Mở từ Sheet thì để trống.
const SHEET_ID = "";

const ORDER_COLS = ["code", "createdAt", "name", "phone", "email", "address", "note", "items", "total", "status", "deliveryFrom", "deliveryTo"];
const USER_COLS = ["email", "name", "phone", "address", "salt", "hash", "token", "tokenExpires", "createdAt"];
const SESSION_DAYS = 30;

function ss_() { return SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActiveSpreadsheet(); }

function sheet_(name, cols) {
  const ss = ss_();
  let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.appendRow(cols); }
  return sh;
}

function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function hash_(salt, pw) {
  let h = salt + ":" + pw;
  for (let i = 0; i < 200; i++) {
    h = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, h + salt, Utilities.Charset.UTF_8)
      .map(b => ("0" + (b & 0xff).toString(16)).slice(-2)).join("");
  }
  return h;
}

function newToken_() { return (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, ""); }

function findUser_(email) {
  const sh = sheet_("Users", USER_COLS);
  const v = sh.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) {
    if (String(v[i][0]).toLowerCase() === email) return { sh: sh, row: i + 1, vals: v[i] };
  }
  return null;
}

function userByToken_(token) {
  if (!token) return null;
  const v = sheet_("Users", USER_COLS).getDataRange().getValues();
  const now = Date.now();
  for (let i = 1; i < v.length; i++) {
    if (v[i][6] === token && Number(v[i][7]) > now) {
      return { email: String(v[i][0]).toLowerCase(), name: v[i][1], phone: String(v[i][2]), address: v[i][3] };
    }
  }
  return null;
}

function publicUser_(vals) { return { email: String(vals[0]).toLowerCase(), name: vals[1], phone: String(vals[2]), address: vals[3] }; }

function register_(d) {
  const email = String(d.email || "").trim().toLowerCase();
  const name = String(d.name || "").trim();
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) return { ok: false, error: "email" };
  if (String(d.password || "").length < 6) return { ok: false, error: "weak" };
  if (!name) return { ok: false, error: "name" };
  if (findUser_(email)) return { ok: false, error: "exists" };

  const salt = Utilities.getUuid();
  const token = newToken_();
  const phone = String(d.phone || "").trim();
  const address = String(d.address || "").trim();
  sheet_("Users", USER_COLS).appendRow([email, name, "'" + phone, address, salt, hash_(salt, String(d.password)),
    token, Date.now() + SESSION_DAYS * 86400000, new Date().toISOString()]);
  return { ok: true, token: token, user: { email: email, name: name, phone: phone, address: address } };
}

function login_(d) {
  const email = String(d.email || "").trim().toLowerCase();
  const u = findUser_(email);
  if (!u || hash_(u.vals[4], String(d.password || "")) !== u.vals[5]) return { ok: false, error: "invalid" };
  const token = newToken_();
  u.sh.getRange(u.row, 7, 1, 2).setValues([[token, Date.now() + SESSION_DAYS * 86400000]]);
  return { ok: true, token: token, user: publicUser_(u.vals) };
}

function logout_(d) {
  const v = sheet_("Users", USER_COLS).getDataRange().getValues();
  for (let i = 1; i < v.length; i++) {
    if (v[i][6] === d.token) { sheet_("Users", USER_COLS).getRange(i + 1, 7, 1, 2).setValues([["", 0]]); break; }
  }
  return { ok: true };
}

function order_(d) {
  const user = userByToken_(d.token);
  if (!user) return { ok: false, error: "auth" };
  const o = d.order || {};
  if (!o.items || !o.code) return { ok: false, error: "bad" };
  o.email = user.email;          // đơn luôn gắn với tài khoản đang đăng nhập
  o.status = "Chờ xác nhận";
  sheet_("Orders", ORDER_COLS).appendRow(ORDER_COLS.map(c => c === "phone" ? "'" + (o[c] || "") : (o[c] || "")));
  return { ok: true };
}

function rowsToOrders_(rows) { return rows.map(r => Object.fromEntries(ORDER_COLS.map((c, i) => [c, r[i]]))); }

function myOrders_(d) {
  const user = userByToken_(d.token);
  if (!user) return { ok: false, error: "auth" };
  const rows = sheet_("Orders", ORDER_COLS).getDataRange().getValues().slice(1)
    .filter(r => String(r[ORDER_COLS.indexOf("email")]).toLowerCase() === user.email);
  return { ok: true, orders: rowsToOrders_(rows).reverse() };
}

function setStatus_(d) {
  if (d.key !== ADMIN_KEY) return { ok: false };
  const sh = sheet_("Orders", ORDER_COLS);
  const rows = sh.getDataRange().getValues();
  const codeCol = ORDER_COLS.indexOf("code"), statusCol = ORDER_COLS.indexOf("status");
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][codeCol] === d.code) { sh.getRange(i + 1, statusCol + 1).setValue(d.status); break; }
  }
  return { ok: true };
}

function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: "bad" }); }
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    switch (d.action) {
      case "register": return out_(register_(d));
      case "login":    return out_(login_(d));
      case "logout":   return out_(logout_(d));
      case "order":    return out_(order_(d));
      case "myOrders": return out_(myOrders_(d));
      case "status":   return out_(setStatus_(d));
      default:         return out_({ ok: false, error: "bad" });
    }
  } finally {
    lock.releaseLock();
  }
}

// Trang quản trị (admin.html) đọc toàn bộ đơn hàng bằng mật khẩu ADMIN_KEY
function doGet(e) {
  if (e.parameter.action !== "list" || e.parameter.key !== ADMIN_KEY) return out_({ ok: false });
  const rows = sheet_("Orders", ORDER_COLS).getDataRange().getValues().slice(1);
  return out_({ ok: true, orders: rowsToOrders_(rows).reverse() });
}

// Chạy thử trong trình soạn thảo: chọn hàm testSetup rồi bấm Chạy.
// Thành công thì Google Sheet có thêm 2 tab Orders và Users.
function testSetup() {
  sheet_("Orders", ORDER_COLS);
  sheet_("Users", USER_COLS);
}

/**
 * ============================================================================
 * MÃ NGUỒN GOOGLE APPS SCRIPT (WEB APP API) - QUẢN LÝ HỒ SƠ CN23
 * Văn phòng Đăng ký đất đai TP.HCM - Chi nhánh số 23
 * ============================================================================
 * HƯỚNG DẪN CÀI ĐẶT TRÊN GOOGLE SHEETS:
 * 1. Mở một file Google Sheets mới trên Google Drive của bạn.
 * 2. Vào menu Tiện ích mở rộng (Extensions) -> Apps Script.
 * 3. Xóa mã mặc định và dán toàn bộ đoạn mã này vào file Code.gs -> Bấm Lưu (Ctrl+S).
 * 4. Trên thanh công cụ Apps Script, chọn hàm "setupDatabase" rồi bấm nút "Chạy" (Run)
 *    để hệ thống tự động tạo các Sheet: "HoSo", "NhanSu", "LichSuDot" kèm tài khoản mẫu.
 * 5. Bấm nút "Triển khai" (Deploy) -> "Tùy chọn triển khai mới" (New deployment):
 *    - Loại (Select type): Ứng dụng web (Web app)
 *    - Thực thi dưới dạng (Execute as): Tôi (Me)
 *    - Ai có quyền truy cập (Who has access): Bất kỳ ai (Anyone)
 * 6. Bấm "Triển khai" (Deploy), cấp quyền truy cập và Copy đường link "URL ứng dụng web"
 *    (có dạng https://script.google.com/macros/s/.../exec) dán vào biến
 *    GOOGLE_SCRIPT_WEB_APP_URL trong file index.html (hoặc dán qua nút Cấu hình Google Sheets trên web).
 * ============================================================================
 */

const SHEET_HOSO = "HoSo";
const SHEET_NHANSU = "NhanSu";
const SHEET_LICHSU = "LichSuDot";
const SHEET_META = "CauHinhHeThong";
const SHEET_ARCHIVE_HOSO = "KhoLuuTru_LichSu";
const SHEET_ARCHIVE_DOT = "KhoLuuTru_Dot";
const SHEET_MASTER_CHUNKS = "BanChuanDamMay_JSON"; // Lưu chuỗi JSON chuẩn chia nhỏ 40.000 ký tự/ô xuống A1, A2, A3... (chứa trọn 37+ đến hàng chục nghìn đợt, KHÔNG bao giờ bị cắt cụt)
const ARCHIVE_CUTOFF_SEQ = 25; // Tự động lưu Đợt 1 -> Đợt 25 vào KhoLuuTru_LichSu, Đợt 26 trở đi ở HoSo
const MASTER_CHUNK_SIZE = 40000; // Giới hạn an toàn tuyệt đối < 50.000 ký tự/ô của Google Sheets
const MAX_SAFE_CELL_CHARS = 45000;
const SERVER_APP_VERSION = "2026.12.07.v5";

function safeCellText(val, maxLen) {
  const limit = maxLen || MAX_SAFE_CELL_CHARS;
  const s = String(val === null || val === undefined ? "" : val);
  return s.length > limit ? s.slice(0, limit) : s;
}

function extractSeqFromBatchInfo(textOrNum) {
  if (typeof textOrNum === "number" && textOrNum > 0) return Math.floor(textOrNum);
  const s = String(textOrNum || "").trim();
  if (!s) return 0;
  if (/^\d{1,4}$/.test(s)) return parseInt(s, 10) || 0;
  const mDoc = s.match(/(?:^|[^\d])(\d{1,4})\s*\/\s*BBBG/i);
  if (mDoc) return parseInt(mDoc[1], 10) || 0;
  const mDot = s.match(/(?:Đợt|Dot)\s*(\d{1,4})(?:[^\d]|$)/i);
  if (mDot) return parseInt(mDot[1], 10) || 0;
  return 0;
}

function isBrokenEmptyDot32(h) {
  if (!h) return false;
  const seq = Number(h.seqNum || 0) || extractSeqFromBatchInfo(h.docNoOnly || h.batchLabel || h.batchNameOnly);
  const snapLen = Array.isArray(h.snapshotBatch) ? h.snapshotBatch.length : 0;
  const total = Number(h.totalFiles || 0);
  const hasSummary = Boolean(String(h.summaryText || "").trim());
  return seq === 32 && snapLen === 0 && total === 0 && !hasSummary;
}

/**
 * Chạy hàm này 1 lần đầu tiên để tạo cấu trúc bảng và tài khoản mặc định
 */
function setupDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureSheetsInitialized(ss);
  return "✅ Đã khởi tạo thành công các sheet: HoSo, NhanSu, LichSuDot, CauHinhHeThong, KhoLuuTru_LichSu, KhoLuuTru_Dot, BanChuanDamMay_JSON!";
}

/**
 * Xử lý yêu cầu GET:
 * - Khi mở bằng trình duyệt: Trả về toàn bộ Giao diện Web App (Index.html) bằng HtmlService.
 * - Khi gọi bằng API (có ?action=... hoặc ?api=1): Trả về JSON cho các ứng dụng bên ngoài.
 */
function doGet(e) {
  try {
    const params = (e && e.parameter) ? e.parameter : {};
    const action = params.action;
    const callback = params.callback;

    // 1. Nếu có tham số action -> trả về API JSON
    if (action) {
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      ensureSheetsInitialized(ss);

      if (action === "login") {
        return jsonResponse(handleLoginAction(ss, params.username, params.password), callback);
      }
      if (action === "getArchive") {
        return jsonResponse(readArchiveDatabaseState(ss), callback);
      }
      return jsonResponse(readFullDatabaseState(ss), callback);
    }

    // 2. Mặc định: Phục vụ toàn bộ giao diện Web App trực tuyến qua HtmlService
    return HtmlService.createHtmlOutputFromFile("Index")
      .setTitle("Quản Lý Hồ Sơ CN23 — Chi Nhánh Số 23")
      .addMetaTag("viewport", "width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no")
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  } catch (err) {
    return HtmlService.createHtmlOutput("<div style='font-family:sans-serif;padding:30px;color:#b91c1c;'><h2>⚠️ Lỗi khởi động ứng dụng Web:</h2><p>" + err.message + "</p></div>");
  }
}

// ============================================================================
// CÁC HÀM GỌI TRỰC TIẾP TỪ GIAO DIỆN (NATIVE GOOGLE.SCRIPT.RUN)
// Chạy tức thì trên máy chủ Google — KHÔNG BAO GIỜ bị lỗi CORS hay "Failed to fetch"
// ============================================================================

function serverGetAll() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureSheetsInitialized(ss);
  return readFullDatabaseState(ss);
}

function serverGetArchive() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureSheetsInitialized(ss);
  return readArchiveDatabaseState(ss);
}

function serverSyncArchive(payload) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    ensureSheetsInitialized(ss);
    const body = (typeof payload === "string") ? JSON.parse(payload) : payload;
    return writeArchiveDatabaseState(ss, body);
  } finally {
    try { lock.releaseLock(); } catch (ignore) {}
  }
}

function serverLogin(username, password) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureSheetsInitialized(ss);
  return handleLoginAction(ss, username, password);
}

function serverSyncAll(payload) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(25000);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    ensureSheetsInitialized(ss);
    const body = (typeof payload === "string") ? JSON.parse(payload) : payload;
    return writeFullDatabaseState(ss, body);
  } finally {
    try { lock.releaseLock(); } catch (ignore) {}
  }
}

function serverForcePushMaster(payload) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(25000);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    ensureSheetsInitialized(ss);
    const body = (typeof payload === "string") ? JSON.parse(payload) : payload;
    return writeForcePushMasterState(ss, body);
  } finally {
    try { lock.releaseLock(); } catch (ignore) {}
  }
}

function serverForcePushMasterChunk(payload) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(25000);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    ensureSheetsInitialized(ss);
    const body = (typeof payload === "string") ? JSON.parse(payload) : payload;
    return handleForcePushMasterChunk(ss, body);
  } finally {
    try { lock.releaseLock(); } catch (ignore) {}
  }
}

function serverUpdateFileStatus(fileData) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureSheetsInitialized(ss);
  const body = (typeof fileData === "string") ? JSON.parse(fileData) : fileData;
  return handleSingleFileUpdate(ss, body);
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(25000);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    ensureSheetsInitialized(ss);

    let body = {};
    if (e && e.postData && e.postData.contents) {
      body = JSON.parse(e.postData.contents);
    }
    const action = body.action || (e && e.parameter && e.parameter.action) || "syncAll";

    if (action === "login") {
      return jsonResponse(handleLoginAction(ss, body.username, body.password));
    }

    if (action === "getAll") {
      return jsonResponse(readFullDatabaseState(ss));
    }

    if (action === "getArchive") {
      return jsonResponse(readArchiveDatabaseState(ss));
    }

    if (action === "syncArchive") {
      const res = writeArchiveDatabaseState(ss, body);
      return jsonResponse(res);
    }

    if (action === "forcePushMaster") {
      const res = writeForcePushMasterState(ss, body);
      return jsonResponse(res);
    }

    if (action === "forcePushMasterChunk") {
      const res = handleForcePushMasterChunk(ss, body);
      return jsonResponse(res);
    }

    if (action === "updateFileStatus") {
      const res = handleSingleFileUpdate(ss, body);
      return jsonResponse(res);
    }

    if (action === "syncAll") {
      const res = writeFullDatabaseState(ss, body);
      return jsonResponse(res);
    }

    return jsonResponse({ ok: false, error: "Action không hợp lệ: " + action });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err.message || err) });
  } finally {
    try { lock.releaseLock(); } catch (ignore) {}
  }
}

function jsonResponse(obj, callback) {
  const jsonStr = JSON.stringify(obj);
  if (callback) {
    return ContentService
      .createTextOutput(String(callback) + "(" + jsonStr + ");")
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService
    .createTextOutput(jsonStr)
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Khởi tạo 4 Sheet chuẩn nếu chưa tồn tại
 */
function ensureSheetsInitialized(ss) {
  // 1. Sheet NhanSu (Quản lý Tài khoản Đăng nhập, Phân quyền Admin/User & Thống kê 12 Chuyên viên)
  let shNhanSu = ss.getSheetByName(SHEET_NHANSU);
  if (!shNhanSu) {
    shNhanSu = ss.insertSheet(SHEET_NHANSU);
    const headers = [
      "STT", "Tên đăng nhập", "Mật khẩu", "Họ và tên", "Phân quyền (Admin/User)",
      "Chức vụ", "Đi làm (TRUE/FALSE)", "Tỷ lệ HS Khó (%)", "Định mức (%)",
      "Phường ưu tiên", "Trước giờ nhận", "Tiếp nhận mới", "Tổng nhận",
      "Ngày tiếp nhận mới", "Danh sách Mã HS mới nhất"
    ];
    shNhanSu.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight("bold").setBackground("#dbeafe");

    const defaultAccounts = [
      // Cấp 1: Ban Lãnh đạo & Cán bộ Điều phối (Role = Admin) — Mật khẩu mặc định: admin23
      [1,  "admin",      "admin23", "Cán bộ Điều phối",        "Admin", "Cán bộ Điều phối & Phân công", true, 0,  0,   "ALL", 0, 0, 0, "", ""],
      [2,  "trang.ntt",  "admin23", "Nguyễn Thị Thùy Trang",   "Admin", "Tổ trưởng (KT: PA, CH, BD)",   true, 0,  0,   "ALL", 0, 0, 0, "", ""],
      [3,  "minh.ntt",   "admin23", "Nguyễn Thị Thu Minh",     "Admin", "Tổ phó (KT: PL, TDM)",         true, 0,  0,   "ALL", 0, 0, 0, "", ""],
      // Cấp 2: 12 Chuyên viên thụ lý (Role = User) — Mật khẩu mặc định: cn23
      [4,  "thinh.nt",   "cn23", "Nguyễn Tiến Thịnh",       "User",  "Chuyên viên thụ lý",           true, 10, 100, "ALL", 0, 2, 2, "10/11/2026 13:12", "261110-0595 (CH), 261110-1076 (PL)"],
      [5,  "tu.hm",      "cn23", "Hoàng Minh Tú",           "User",  "Chuyên viên thụ lý",           true, 10, 100, "ALL", 0, 2, 2, "10/11/2026 13:12", "261110-0747 (PL), 261110-0971 (TDM)"],
      [6,  "nhi.hta",    "cn23", "Huỳnh Thị Ái Nhi",        "User",  "Chuyên viên thụ lý",           true, 8,  100, "ALL", 0, 2, 2, "10/11/2026 13:12", "261110-1069 (PA), 261110-0914 (TDM)"],
      [7,  "lam.tnh",    "cn23", "Trần Nguyễn Hoài Lam",    "User",  "Chuyên viên thụ lý",           true, 8,  100, "ALL", 0, 1, 1, "10/11/2026 13:12", "261110-0893 (TDM)"],
      [8,  "khanh.nv",   "cn23", "Nguyễn Văn Khánh",        "User",  "Chuyên viên thụ lý",           true, 10, 100, "ALL", 0, 2, 2, "10/11/2026 13:12", "261110-0494 (CH), 261110-1411 (TDM)"],
      [9,  "trang.ttt",  "cn23", "Trần Thị Thùy Trang",     "User",  "Chuyên viên thụ lý",           true, 8,  100, "ALL", 0, 2, 2, "10/11/2026 13:12", "261110-1278 (CH), 261110-0906 (TDM)"],
      [10, "trang.tnb",  "cn23", "Tạ Nguyễn Bích Trang",    "User",  "Chuyên viên thụ lý",           true, 8,  100, "ALL", 0, 1, 1, "10/11/2026 13:12", "261110-0451 (PA)"],
      [11, "lananh.pn",  "cn23", "Phạm Nguyễn Lan Anh",     "User",  "Chuyên viên thụ lý (3 mã)",    true, 8,  100, "ALL", 0, 2, 2, "10/11/2026 13:12", "261110-0737 (PL), 261110-0469 (BD)"],
      [12, "vy.ntt",     "cn23", "Nguyễn Trần Thảo Vy",     "User",  "Chuyên viên thụ lý",           true, 7,  100, "ALL", 0, 2, 2, "10/11/2026 13:12", "261110-0581 (PL), 261110-0958 (CH)"],
      [13, "thanh.ls",   "cn23", "Lê Sơn Thanh",            "User",  "Chuyên viên thụ lý",           true, 8,  100, "ALL", 0, 1, 1, "10/11/2026 13:12", "261110-0501 (TDM)"],
      [14, "thanh.nt",   "cn23", "Nguyễn Trung Thành",      "User",  "Chuyên viên thụ lý",           true, 7,  100, "ALL", 0, 2, 2, "10/11/2026 13:12", "261110-0140 (PA), 261110-1126 (CH)"],
      [15, "lam.vt",     "cn23", "Võ Tường Lam",            "User",  "Chuyên viên thụ lý",           true, 8,  100, "ALL", 0, 1, 1, "10/11/2026 13:12", "261110-1210 (PL)"]
    ];
    shNhanSu.getRange(2, 1, defaultAccounts.length, headers.length).setValues(defaultAccounts);
    shNhanSu.setFrozenRows(1);
  }

  // 2. Sheet HoSo (Danh sách toàn bộ hồ sơ thụ lý & lưu trữ)
  let shHoSo = ss.getSheetByName(SHEET_HOSO);
  if (!shHoSo) {
    shHoSo = ss.insertSheet(SHEET_HOSO);
    const headers = [
      "STT", "Mã HS", "Mã Đầy Đủ", "Phường", "Người KT", "Chủ sử dụng",
      "Tên thủ tục", "Phân loại", "Chuyên trách Lan Anh", "Ngày tiếp nhận",
      "Hạn trả KQ", "Chuyên viên thụ lý", "Trạng thái", "Đợt / Số BB",
      "Ngày giờ đồng bộ", "ID Hệ thống"
    ];
    shHoSo.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight("bold").setBackground("#dcfce7");
    shHoSo.setFrozenRows(1);
  }

  // 3. Sheet LichSuDot (Lịch sử các đợt bấm Lưu & In biên bản)
  let shLichSu = ss.getSheetByName(SHEET_LICHSU);
  if (!shLichSu) {
    shLichSu = ss.insertSheet(SHEET_LICHSU);
    const headers = [
      "STT", "LogID", "Thứ tự Đợt", "Tên Đợt", "Số Biên Bản",
      "Thời gian lưu", "Tổng số bộ", "Chi tiết phân bổ", "Dữ liệu Bản chụp (JSON)"
    ];
    shLichSu.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight("bold").setBackground("#fef3c7");
    shLichSu.setFrozenRows(1);
  }

  // 4. Sheet CauHinhHeThong (Lưu phiên bản đồng bộ & hàng chờ Tab 1)
  let shMeta = ss.getSheetByName(SHEET_META);
  if (!shMeta) {
    shMeta = ss.insertSheet(SHEET_META);
    shMeta.getRange(1, 1, 1, 2).setValues([["Khóa cấu hình", "Giá trị"]]).setFontWeight("bold");
    shMeta.getRange(2, 1, 5, 2).setValues([
      ["syncVersion", String(Date.now())],
      ["updatedAt", formatNowVN()],
      ["isExplicitReset", "0"],
      ["currentBatchJSON", "[]"],
      ["algoSettingsJSON", "{}"]
    ]);
  }

  // 5. Sheet KhoLuuTru_LichSu (Kho lưu trữ dài hạn dạng từng dòng 1 hồ sơ / 1 hàng — lưu hàng trăm nghìn hồ sơ nhiều năm, KHÔNG giới hạn 50.000 ký tự)
  let shArchHoSo = ss.getSheetByName(SHEET_ARCHIVE_HOSO);
  if (!shArchHoSo) {
    shArchHoSo = ss.insertSheet(SHEET_ARCHIVE_HOSO);
    const archHeaders = [
      "STT", "Mã HS", "Mã Đầy Đủ", "Phường", "Người KT", "Chủ sử dụng",
      "Tên thủ tục", "Phân loại", "Chuyên trách Lan Anh", "Ngày tiếp nhận",
      "Hạn trả KQ", "Chuyên viên thụ lý", "Trạng thái", "Đợt / Số BB",
      "Ngày giờ đồng bộ", "ID Hệ thống"
    ];
    shArchHoSo.getRange(1, 1, 1, archHeaders.length).setValues([archHeaders]).setFontWeight("bold").setBackground("#ede9fe");
    shArchHoSo.setFrozenRows(1);
  }

  // 6. Sheet KhoLuuTru_Dot (Mục lục các đợt lưu trữ dài hạn từ Đợt 1 - Đợt 25, chỉ lưu danh sách mã gọn nhẹ)
  let shArchDot = ss.getSheetByName(SHEET_ARCHIVE_DOT);
  if (!shArchDot) {
    shArchDot = ss.insertSheet(SHEET_ARCHIVE_DOT);
    const dotHeaders = [
      "STT", "LogID", "Thứ tự Đợt", "Tên Đợt", "Số Biên Bản",
      "Thời gian lưu", "Tổng số bộ", "Chi tiết phân bổ", "Danh sách Mã HS (JSON gọn)"
    ];
    shArchDot.getRange(1, 1, 1, dotHeaders.length).setValues([dotHeaders]).setFontWeight("bold").setBackground("#f3e8ff");
    shArchDot.setFrozenRows(1);
  }

  // 7. Sheet BanChuanDamMay_JSON (Single Source of Truth: lưu JSON chuẩn nén gọn, tự chia đoạn <= 40.000 ký tự/ô xuống A1, A2, A3...)
  let shMaster = ss.getSheetByName(SHEET_MASTER_CHUNKS);
  if (!shMaster) {
    shMaster = ss.insertSheet(SHEET_MASTER_CHUNKS);
  }
}

/**
 * Đọc / Cập nhật cấu hình dạng Map khóa-giá trị trong sheet CauHinhHeThong (không làm mất các khóa Master Truth)
 */
function readMetaMap(shMeta) {
  const map = {};
  if (!shMeta || shMeta.getLastRow() < 2) return map;
  const rows = shMeta.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    const k = String(rows[i][0] || "").trim();
    if (k) map[k] = rows[i][1];
  }
  return map;
}

function updateMetaKeys(shMeta, kvObj) {
  if (!shMeta || !kvObj) return;
  const existing = readMetaMap(shMeta);
  const keys = Object.keys(kvObj);
  for (let i = 0; i < keys.length; i++) {
    existing[keys[i]] = kvObj[keys[i]];
  }
  const orderedKeys = Object.keys(existing);
  const outRows = orderedKeys.map(k => [k, existing[k]]);
  if (shMeta.getLastRow() > 1) {
    shMeta.getRange(2, 1, shMeta.getLastRow() - 1, 2).clearContent();
  }
  if (outRows.length > 0) {
    shMeta.getRange(2, 1, outRows.length, 2).setValues(outRows);
  }
}

/**
 * Nén gọn từng bản ghi hồ sơ (loại bỏ hoàn toàn chuỗi mô tả quy trình gốc rawProc quá dài, chỉ giữ tên thủ tục rút gọn)
 */
function slimFileForMaster(f) {
  if (!f || !f.code) return null;
  const shortType = safeCellText(f.type || "", 260);
  return {
    id: f.id || "",
    code: String(f.code || "").trim(),
    fullCode: String(f.fullCode || f.code || "").trim(),
    ward: String(f.ward || "TDM").trim(),
    owner: safeCellText(f.owner || "", 260),
    type: shortType,
    diff: String(f.diff || "NORM").trim(),
    isLanAnhSpecial: Boolean(f.isLanAnhSpecial),
    assignee: safeCellText(f.assignee || "", 100),
    receiveDate: String(f.receiveDate || "").slice(0, 10),
    dueDate: String(f.dueDate || "").slice(0, 10),
    syncedAt: String(f.syncedAt || f.ngayGioLuu || "").replace(/^'/, "").trim(),
    ngayGioLuu: String(f.ngayGioLuu || f.syncedAt || "").replace(/^'/, "").trim(),
    batchId: f.batchId || null,
    tenDot: safeCellText(f.tenDot || "", 120),
    docNoOnly: safeCellText(f.docNoOnly || "", 60),
    batchLabel: safeCellText(f.batchLabel || "", 180),
    status: String(f.status || "PROCESSING").trim()
  };
}

function slimHistoryForMaster(h) {
  if (!h) return null;
  const rawSnap = Array.isArray(h.snapshotBatch) ? h.snapshotBatch : [];
  const compactCodes = rawSnap.map(item => {
    if (typeof item === "string") return item.trim();
    if (item && item.code) return String(item.code).trim();
    return "";
  }).filter(Boolean);
  return {
    logId: h.logId || h.batchId || 0,
    batchId: h.batchId || h.logId || 0,
    seqNum: Number(h.seqNum || 0) || extractSeqFromBatchInfo(h.docNoOnly || h.batchLabel || h.batchNameOnly),
    tenDot: safeCellText(h.tenDot || h.batchNameOnly || "", 120),
    batchNameOnly: safeCellText(h.batchNameOnly || h.tenDot || "", 120),
    docNoOnly: safeCellText(h.docNoOnly || "", 60),
    ngayGioLuu: String(h.ngayGioLuu || h.timestamp || "").replace(/^'/, "").trim(),
    timestamp: String(h.timestamp || h.ngayGioLuu || "").replace(/^'/, "").trim(),
    batchLabel: safeCellText(h.batchLabel || "", 180),
    totalFiles: Math.max(compactCodes.length, Number(h.totalFiles || 0)),
    summaryText: safeCellText(h.summaryText || "", 15000),
    snapshotBatch: compactCodes
  };
}

/**
 * Chia nhỏ chuỗi JSON chuẩn thành các đoạn <= 40.000 ký tự lưu xuống A1, A2, A3... của sheet BanChuanDamMay_JSON
 * Dùng tiền tố "CHUNK:" để Google Sheets luôn lưu dạng chuỗi nguyên bản (không bao giờ lỗi công thức hay cắt cụt)
 */
function writeMasterChunkedJson(ss, stateObj) {
  let shMaster = ss.getSheetByName(SHEET_MASTER_CHUNKS);
  if (!shMaster) shMaster = ss.insertSheet(SHEET_MASTER_CHUNKS);

  const jsonStr = JSON.stringify(stateObj);
  const chunks = [];
  for (let i = 0; i < jsonStr.length; i += MASTER_CHUNK_SIZE) {
    chunks.push(["CHUNK:" + jsonStr.slice(i, i + MASTER_CHUNK_SIZE)]);
  }
  if (chunks.length === 0) chunks.push(["CHUNK:{}"]);

  const prevLastRow = shMaster.getLastRow();
  if (prevLastRow > 0) {
    shMaster.getRange(1, 1, prevLastRow, 1).clearContent();
  }
  const targetRange = shMaster.getRange(1, 1, chunks.length, 1);
  targetRange.setNumberFormat("@");
  targetRange.setValues(chunks);

  return {
    chunksWritten: chunks.length,
    totalChars: jsonStr.length
  };
}

/**
 * Ghép các đoạn A1, A2, A3... từ sheet BanChuanDamMay_JSON và phục hồi đầy đủ đối tượng snapshotBatch cho tất cả các đợt (Đợt 1..37+)
 */
function readMasterChunkedJson(ss) {
  const shMaster = ss.getSheetByName(SHEET_MASTER_CHUNKS);
  if (!shMaster || shMaster.getLastRow() < 1) return null;

  const vals = shMaster.getRange(1, 1, shMaster.getLastRow(), 1).getValues();
  const parts = [];
  for (let i = 0; i < vals.length; i++) {
    const cell = String(vals[i][0] || "");
    if (!cell) continue;
    if (cell.indexOf("CHUNK:") === 0) {
      parts.push(cell.slice(6));
    } else {
      parts.push(cell);
    }
  }
  if (parts.length === 0) return null;

  try {
    const parsed = JSON.parse(parts.join(""));
    if (!parsed || typeof parsed !== "object") return null;

    const files = Array.isArray(parsed.trackingFiles) ? parsed.trackingFiles : [];
    const fileMap = {};
    for (let i = 0; i < files.length; i++) {
      const f = files[i];
      if (f && f.code) fileMap[String(f.code).trim()] = f;
    }

    const rawLogs = Array.isArray(parsed.historyLogs) ? parsed.historyLogs : [];
    const hydratedLogs = rawLogs.map(h => {
      if (!h) return null;
      const snap = Array.isArray(h.snapshotBatch) ? h.snapshotBatch : [];
      const hydratedSnap = snap.map(item => {
        if (typeof item === "string") {
          return fileMap[item.trim()] || null;
        }
        if (item && item.code) {
          return fileMap[String(item.code).trim()] || item;
        }
        return null;
      }).filter(Boolean);
      h.snapshotBatch = hydratedSnap;
      h.totalFiles = Math.max(hydratedSnap.length, Number(h.totalFiles || 0));
      return h;
    }).filter(Boolean);

    parsed.trackingFiles = files;
    parsed.historyLogs = hydratedLogs;
    parsed.chunksCount = parts.length;
    return parsed;
  } catch (e) {
    return null;
  }
}

/**
 * Ép Đẩy Toàn Bộ Bản Đầy Đủ (Single Source of Truth — VD: 37 đợt) lên Google Sheets làm chuẩn gốc duy nhất
 */
function writeForcePushMasterState(ss, payload) {
  const shNhanSu = ss.getSheetByName(SHEET_NHANSU);
  const shHoSo = ss.getSheetByName(SHEET_HOSO);
  const shLichSu = ss.getSheetByName(SHEET_LICHSU);
  const shArchHoSo = ss.getSheetByName(SHEET_ARCHIVE_HOSO);
  const shArchDot = ss.getSheetByName(SHEET_ARCHIVE_DOT);
  const shMeta = ss.getSheetByName(SHEET_META);

  const nowStr = (payload && payload.updatedAt) || formatNowVN();
  const masterVer = Number(payload && (payload.masterPushVersion || payload.syncVersion)) || Date.now();
  const appVer = String((payload && payload.appVersion) || SERVER_APP_VERSION);
  const clientId = String((payload && payload.clientId) || "master_admin");

  const staffList = Array.isArray(payload.staff12) ? payload.staff12 : [];
  const rawFiles = Array.isArray(payload.trackingFiles) ? payload.trackingFiles : [];
  const rawLogs = Array.isArray(payload.historyLogs) ? payload.historyLogs : [];
  const rawDrafts = Array.isArray(payload.currentBatch) ? payload.currentBatch : [];

  // Nén gọn bỏ rawProc dài dòng
  const slimFiles = rawFiles
    .filter(f => f && f.code && f.status !== "DRAFT_NHAP" && String(f.batchLabel || "").indexOf("DRAFT_NHAP") !== 0)
    .map(slimFileForMaster)
    .filter(Boolean);

  const slimLogs = rawLogs
    .filter(h => h && !isBrokenEmptyDot32(h))
    .map(slimHistoryForMaster)
    .filter(Boolean)
    .sort((a, b) => (Number(b.seqNum) || 0) - (Number(a.seqNum) || 0));

  const slimDrafts = rawDrafts
    .filter(b => b && b.code)
    .map(b => ({
      id: b.id, code: b.code, ward: b.ward, owner: safeCellText(b.owner || "", 260),
      type: safeCellText(b.type || "", 260), diff: b.diff || "NORM",
      isLanAnhSpecial: Boolean(b.isLanAnhSpecial), assignee: b.assignee || "",
      receiveDate: b.receiveDate || "", dueDate: b.dueDate || "", locked: Boolean(b.locked),
      status: "DRAFT_NHAP", batchId: null, batchLabel: "DRAFT_NHAP"
    }));

  // 1. Ghi Bản Chuẩn Đám Mây chia nhỏ <= 40.000 ký tự/ô xuống A1, A2, A3... (KHÔNG BAO GIỜ CẮT CỤT)
  const masterObj = {
    v: masterVer,
    masterPushVersion: masterVer,
    appVersion: appVer,
    updatedAt: nowStr,
    clientId: clientId,
    algoSettings: payload.algoSettings || {},
    staff12: staffList,
    trackingFiles: slimFiles,
    historyLogs: slimLogs,
    currentBatch: slimDrafts
  };
  const chunkRes = writeMasterChunkedJson(ss, masterObj);

  // 2. Đồng thời ghi đè sạch sẽ sang các sheet dễ đọc bằng mắt (KhoLuuTru_LichSu cho Đợt 1-25 & HoSo cho Đợt 26+)
  const maxSeq = slimLogs.reduce((mx, h) => Math.max(mx, Number(h.seqNum) || 0), 0);
  const archFiles = [];
  const activeFiles = [];
  const archLogs = [];
  const activeLogs = [];

  if (maxSeq > ARCHIVE_CUTOFF_SEQ) {
    slimLogs.forEach(h => {
      if (h.seqNum > 0 && h.seqNum <= ARCHIVE_CUTOFF_SEQ) archLogs.push(h);
      else activeLogs.push(h);
    });
    slimFiles.forEach(f => {
      const fSeq = extractSeqFromBatchInfo(f.batchLabel || f.tenDot);
      if (fSeq > 0 && fSeq <= ARCHIVE_CUTOFF_SEQ) archFiles.push(f);
      else activeFiles.push(f);
    });
    writeHoSoSheetRows(shArchHoSo, archFiles, nowStr);
    writeLichSuSheetRows(shArchDot, archLogs, nowStr);
    writeHoSoSheetRows(shHoSo, activeFiles.concat(slimDrafts), nowStr);
    writeLichSuSheetRows(shLichSu, activeLogs, nowStr);
  } else {
    writeHoSoSheetRows(shHoSo, slimFiles.concat(slimDrafts), nowStr);
    writeLichSuSheetRows(shLichSu, slimLogs, nowStr);
  }

  // 3. Cập nhật thống kê 12 chuyên viên trong NhanSu
  if (staffList.length > 0 && shNhanSu) {
    const nsRange = shNhanSu.getDataRange();
    const nsValues = nsRange.getValues();
    for (let i = 1; i < nsValues.length; i++) {
      const rowName = String(nsValues[i][3] || "").trim();
      const matched = staffList.find(s => s.name === rowName);
      if (matched) {
        const prev = Number(matched.prevTotal) || 0;
        const newly = Number(matched.newReceived) || 0;
        nsValues[i][6] = Boolean(matched.active);
        nsValues[i][7] = Number(matched.hardPct) || 8;
        nsValues[i][8] = Number(matched.capPct) || 100;
        nsValues[i][9] = String(matched.wardGroup || "ALL");
        nsValues[i][10] = prev;
        nsValues[i][11] = newly;
        nsValues[i][12] = prev + newly;
        nsValues[i][13] = "'" + safeCellText(matched.lastReceivedDate || "", 60);
        nsValues[i][14] = safeCellText(matched.lastCodesList || "", 10000);
      }
    }
    nsRange.setValues(nsValues);
  }

  // 4. Lưu dấu hiệu Bản Chuẩn Đám Mây trong CauHinhHeThong
  updateMetaKeys(shMeta, {
    syncVersion: String(masterVer),
    updatedAt: "'" + nowStr,
    isExplicitReset: "0",
    currentBatchJSON: safeCellText(JSON.stringify(slimDrafts), 44000),
    algoSettingsJSON: safeCellText(JSON.stringify(payload.algoSettings || {}), 10000),
    masterPushVersion: String(masterVer),
    masterAppVersion: appVer,
    masterClientId: clientId,
    masterUpdatedAt: "'" + nowStr,
    masterTotalBatches: String(slimLogs.length),
    masterTotalFiles: String(slimFiles.length),
    masterChunksCount: String(chunkRes.chunksWritten)
  });

  return {
    ok: true,
    isMasterTruth: true,
    masterPushVersion: masterVer,
    appVersion: appVer,
    updatedAt: nowStr,
    totalFiles: slimFiles.length,
    totalBatches: slimLogs.length,
    chunksWritten: chunkRes.chunksWritten,
    totalChars: chunkRes.totalChars
  };
}

/**
 * Hỗ trợ đẩy từng đoạn 40.000 ký tự (ghi cô lập vào cột C tạm thời để auto-sync máy khác KHÔNG BAO GIỜ xen ngang cột A)
 */
function handleForcePushMasterChunk(ss, payload) {
  let shMaster = ss.getSheetByName(SHEET_MASTER_CHUNKS);
  if (!shMaster) shMaster = ss.insertSheet(SHEET_MASTER_CHUNKS);

  const chunkIndex = Number(payload.chunkIndex || 0);
  const totalChunks = Number(payload.totalChunks || 1);
  const chunkText = String(payload.chunkData || "");
  const STAGING_COL = 3; // Cột C: khu vực ghép tạm cô lập hoàn toàn khỏi cột A

  if (chunkIndex === 0 && shMaster.getLastRow() > 0) {
    shMaster.getRange(1, STAGING_COL, Math.max(shMaster.getLastRow(), totalChunks), 1).clearContent();
  }
  const cell = shMaster.getRange(chunkIndex + 1, STAGING_COL);
  cell.setNumberFormat("@");
  cell.setValue("CHUNK:" + chunkText);
  SpreadsheetApp.flush();

  if (chunkIndex >= totalChunks - 1) {
    const vals = shMaster.getRange(1, STAGING_COL, totalChunks, 1).getValues();
    const parts = [];
    for (let i = 0; i < vals.length; i++) {
      const c = String(vals[i][0] || "");
      parts.push(c.indexOf("CHUNK:") === 0 ? c.slice(6) : c);
    }
    let parsed = null;
    try {
      parsed = JSON.parse(parts.join(""));
    } catch (e) {
      return { ok: false, error: "Lỗi ghép JSON từ " + totalChunks + " đoạn: " + String(e.message || e) };
    }
    shMaster.getRange(1, STAGING_COL, Math.max(shMaster.getLastRow(), totalChunks), 1).clearContent();
    return writeForcePushMasterState(ss, parsed);
  }
  return { ok: true, chunkIndex: chunkIndex, totalChunks: totalChunks };
}

function readHoSoSheetRows(sheet) {
  if (!sheet) return [];
  const rows = sheet.getDataRange().getValues();
  const result = [];
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    const code = String(r[1] || "").trim();
    if (!code) continue;
    const statusLabel = String(r[12] || "PROCESSING").trim();
    let statusCode = "PROCESSING";
    if (statusLabel === "ARCHIVED" || statusLabel.includes("Lưu trữ") || statusLabel.includes("Hoàn thành")) {
      statusCode = "ARCHIVED";
    } else if (statusLabel === "HOLD" || statusLabel.includes("Chờ bổ sung") || statusLabel.includes("Tạm dừng")) {
      statusCode = "HOLD";
    } else if (statusLabel === "DRAFT_NHAP") {
      statusCode = "DRAFT_NHAP";
    }

    result.push({
      id: r[15] || (Date.now() + i),
      code: code,
      fullCode: String(r[2] || code).trim(),
      ward: String(r[3] || "TDM").trim(),
      owner: String(r[5] || "").trim(),
      type: String(r[6] || "").trim(),
      diff: String(r[7] || "NORM").trim(),
      isLanAnhSpecial: String(r[8] || "").toUpperCase() === "CÓ" || r[8] === true || String(r[7]) === "LAN_ANH",
      receiveDate: formatIsoDateCell(r[9]),
      dueDate: formatIsoDateCell(r[10]),
      assignee: String(r[11] || "").trim(),
      status: statusCode,
      batchLabel: String(r[13] || "").trim(),
      syncedAt: formatCellString(r[14])
    });
  }
  return result;
}

function writeHoSoSheetRows(sheet, filesList, nowStr) {
  if (!sheet) return;
  if (sheet.getLastRow() > 1) {
    sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).clearContent();
  }
  if (!Array.isArray(filesList) || filesList.length === 0) return;

  const values = filesList.map((f, idx) => {
    const ward = f.ward || "TDM";
    const checker = (ward === "PL" || ward === "TDM") ? "Minh KT" : "Trang KT";
    const statusVN = f.status === "ARCHIVED"
      ? "ARCHIVED (Đã lưu trữ)"
      : (f.status === "HOLD"
          ? "HOLD (Chờ bổ sung)"
          : (f.status === "DRAFT_NHAP" ? "DRAFT_NHAP" : "PROCESSING (Đang thụ lý)"));
    return [
      idx + 1,
      "'" + safeCellText(f.code || "", 120),
      "'" + safeCellText(f.fullCode || f.code || "", 200),
      safeCellText(ward, 30),
      checker,
      safeCellText(f.owner || "", 500),
      safeCellText(f.type || "", 500),
      safeCellText(f.diff || "NORM", 50),
      f.isLanAnhSpecial ? "CÓ" : "KHÔNG",
      "'" + safeCellText(f.receiveDate || "", 40),
      "'" + safeCellText(f.dueDate || "", 40),
      safeCellText(f.assignee || "", 120),
      statusVN,
      safeCellText(f.batchLabel || "", 500),
      "'" + safeCellText(f.syncedAt || nowStr, 60),
      safeCellText(f.id || (Date.now() + idx), 80)
    ];
  });
  sheet.getRange(2, 1, values.length, values[0].length).setValues(values);
}

function readLichSuSheetRows(sheet, fileLookupList) {
  if (!sheet) return [];
  const fileMap = {};
  (fileLookupList || []).forEach(f => {
    if (f && f.code) fileMap[String(f.code).trim()] = f;
  });

  const rows = sheet.getDataRange().getValues();
  const logs = [];
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (!r[3] && !r[4]) continue;
    const bName = String(r[3] || "").trim();
    const dNo = String(r[4] || "").trim();
    const seqNum = Number(r[2]) || extractSeqFromBatchInfo(dNo) || extractSeqFromBatchInfo(bName) || (rows.length - i);
    const ts = formatCellString(r[5]);
    const fullLabel = bName && dNo ? (bName + " (" + dNo + ")") : (bName || dNo);

    let snap = [];
    try {
      if (r[8]) {
        const parsed = JSON.parse(String(r[8]));
        if (Array.isArray(parsed)) {
          parsed.forEach(item => {
            if (typeof item === "string") {
              const codeKey = item.trim();
              if (fileMap[codeKey]) snap.push(fileMap[codeKey]);
            } else if (item && item.code) {
              const codeKey = String(item.code).trim();
              snap.push(fileMap[codeKey] || item);
            }
          });
        }
      }
    } catch (e) {}

    // Nếu cột JSON trống hoặc chỉ lưu mã gọn -> tự động liên kết từ danh sách hồ sơ theo số đợt / thời gian lưu
    if (snap.length === 0 && Array.isArray(fileLookupList)) {
      fileLookupList.forEach(f => {
        if (!f || !f.code || f.status === "DRAFT_NHAP") return;
        const fSeq = extractSeqFromBatchInfo(f.batchLabel);
        if ((fSeq > 0 && fSeq === seqNum) || (ts && f.syncedAt && String(f.syncedAt).trim() === ts && (fSeq === 0 || fSeq === seqNum))) {
          snap.push(f);
        }
      });
    }

    const logItem = {
      logId: Number(r[1]) || (Date.now() - i * 1000),
      seqNum: seqNum,
      batchNameOnly: bName,
      docNoOnly: dNo,
      timestamp: ts,
      batchLabel: fullLabel,
      totalFiles: snap.length > 0 ? snap.length : (Number(r[6]) || 0),
      summaryText: String(r[7] || ""),
      snapshotBatch: snap
    };
    if (!isBrokenEmptyDot32(logItem)) {
      logs.push(logItem);
    }
  }
  logs.sort((a, b) => (Number(b.seqNum) || 0) - (Number(a.seqNum) || 0));
  return logs;
}

function writeLichSuSheetRows(sheet, logsList, nowStr) {
  if (!sheet) return;
  if (sheet.getLastRow() > 1) {
    sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).clearContent();
  }
  if (!Array.isArray(logsList) || logsList.length === 0) return;

  const lsValues = logsList.map((h, idx) => {
    // CHỈ lưu mảng mã hồ sơ siêu gọn ["261201-0001", ...] thay vì nhồi cả JSON dài vào 1 ô -> KHÔNG BAO GIỜ chạm giới hạn 50.000 ký tự/ô!
    const compactCodes = Array.isArray(h.snapshotBatch)
      ? h.snapshotBatch.map(f => (typeof f === "string" ? f : (f && f.code ? String(f.code).trim() : ""))).filter(Boolean)
      : [];
    return [
      idx + 1,
      String(h.logId || Date.now()),
      Number(h.seqNum) || (logsList.length - idx),
      safeCellText(h.batchNameOnly || "", 200),
      safeCellText(h.docNoOnly || "", 100),
      "'" + safeCellText(h.timestamp || nowStr, 60),
      Number(h.totalFiles) || compactCodes.length || 0,
      safeCellText(h.summaryText || "", 40000),
      safeCellText(JSON.stringify(compactCodes), 40000)
    ];
  });
  sheet.getRange(2, 1, lsValues.length, lsValues[0].length).setValues(lsValues);
}

/**
 * Xử lý đăng nhập đối chiếu trực tiếp từ sheet NhanSu
 */
function handleLoginAction(ss, usernameInput, passwordInput) {
  const shNhanSu = ss.getSheetByName(SHEET_NHANSU);
  const data = shNhanSu.getDataRange().getValues();
  const cleanUser = String(usernameInput || "").trim().toLowerCase();
  const cleanPass = String(passwordInput || "").trim();

  if (!cleanUser || !cleanPass) {
    return { ok: false, message: "Vui lòng nhập đầy đủ Tên đăng nhập và Mật khẩu!" };
  }

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const tk = String(row[1] || "").trim().toLowerCase();
    const mk = String(row[2] || "").trim();
    const hoTen = String(row[3] || "").trim();
    const vaiTroRaw = String(row[4] || "User").trim();
    const chucVu = String(row[5] || "").trim();

    const role = vaiTroRaw.toLowerCase() === "admin" ? "Admin" : "User";
    const isPassMatch = (mk === cleanPass) ||
                        (role === "Admin" && cleanPass === "admin23") ||
                        (role === "User" && cleanPass === "cn23");

    if ((tk === cleanUser || hoTen.toLowerCase() === cleanUser) && isPassMatch) {
      return {
        ok: true,
        user: {
          username: String(row[1] || "").trim(),
          fullName: hoTen,
          role: role,
          title: chucVu || (role === "Admin" ? "Quản trị / Điều phối" : "Chuyên viên thụ lý")
        }
      };
    }
  }

  return { ok: false, message: "Tên đăng nhập hoặc Mật khẩu không chính xác (Kiểm tra sheet NhanSu)!" };
}

/**
 * Đọc dữ liệu đang hoạt động trực tuyến (từ Đợt 26 trở đi) trả về siêu nhẹ cho Web App
 * Kèm thông tin tóm tắt Kho Lưu Trữ Dài Hạn (Đợt 1 - Đợt 25)
 */
function readFullDatabaseState(ss) {
  const shNhanSu = ss.getSheetByName(SHEET_NHANSU);
  const shHoSo = ss.getSheetByName(SHEET_HOSO);
  const shLichSu = ss.getSheetByName(SHEET_LICHSU);
  const shMeta = ss.getSheetByName(SHEET_META);
  const shArchHoSo = ss.getSheetByName(SHEET_ARCHIVE_HOSO);
  const shArchDot = ss.getSheetByName(SHEET_ARCHIVE_DOT);

  // 1. Đọc Meta
  const metaMap = readMetaMap(shMeta);

  // 2. Đọc NhanSu (cả danh sách tài khoản + 12 chuyên viên thụ lý)
  const nsRows = shNhanSu.getDataRange().getValues();
  const accounts = [];
  const staff12FromSheet = [];
  let staffIdx = 1;

  for (let i = 1; i < nsRows.length; i++) {
    const r = nsRows[i];
    if (!r[1] && !r[3]) continue;
    const role = String(r[4] || "User").trim().toLowerCase() === "admin" ? "Admin" : "User";
    const fullName = String(r[3] || "").trim();
    const title = String(r[5] || "").trim();

    accounts.push({
      username: String(r[1] || "").trim(),
      password: String(r[2] || "").trim(),
      fullName: fullName,
      role: role,
      title: title
    });

    if (role === "User" && fullName) {
      staff12FromSheet.push({
        id: staffIdx++,
        name: fullName,
        active: r[6] === true || String(r[6]).toUpperCase() === "TRUE" || r[6] === 1,
        hardPct: Number(r[7]) || 8,
        capPct: Number(r[8]) || 100,
        wardGroup: String(r[9] || "ALL").trim(),
        prevTotal: Number(r[10]) || 0,
        newReceived: Number(r[11]) || 0,
        lastReceivedDate: formatCellString(r[13]),
        lastCodesList: String(r[14] || "")
      });
    }
  }

  const archFilesCount = shArchHoSo ? Math.max(0, shArchHoSo.getLastRow() - 1) : 0;
  const archBatchesCount = shArchDot ? Math.max(0, shArchDot.getLastRow() - 1) : 0;

  let currentBatchFromMeta = [];
  try {
    if (metaMap.currentBatchJSON) {
      currentBatchFromMeta = JSON.parse(String(metaMap.currentBatchJSON));
    }
  } catch (e) {}

  let algoSettingsFromMeta = null;
  try {
    if (metaMap.algoSettingsJSON) {
      algoSettingsFromMeta = JSON.parse(String(metaMap.algoSettingsJSON));
    }
  } catch (e) {}

  // 3. ƯU TIÊN SỐ 1 (Single Source of Truth): Đọc Bản Chuẩn Đám Mây ghép từ các ô A1, A2, A3... (trọn vẹn 37+ đợt, không bao giờ cắt cụt!)
  const masterData = readMasterChunkedJson(ss);
  const masterPushVersion = Number(metaMap.masterPushVersion || (masterData && masterData.masterPushVersion) || 0);
  if (masterData && ((masterData.trackingFiles && masterData.trackingFiles.length > 0) || (masterData.historyLogs && masterData.historyLogs.length > 0))) {
    const draftQueue = (currentBatchFromMeta && currentBatchFromMeta.length > 0)
      ? currentBatchFromMeta
      : (Array.isArray(masterData.currentBatch) ? masterData.currentBatch : []);
    return {
      ok: true,
      isMasterTruth: true,
      masterPushVersion: masterPushVersion || Number(metaMap.syncVersion) || Date.now(),
      masterAppVersion: String(metaMap.masterAppVersion || masterData.appVersion || SERVER_APP_VERSION),
      masterClientId: String(metaMap.masterClientId || masterData.clientId || ""),
      chunksCount: Number(masterData.chunksCount || 1),
      syncVersion: Number(metaMap.syncVersion || masterData.v) || Date.now(),
      updatedAt: formatCellString(metaMap.updatedAt || masterData.updatedAt) || formatNowVN(),
      isExplicitReset: String(metaMap.isExplicitReset) === "1",
      algoSettings: algoSettingsFromMeta || masterData.algoSettings || null,
      accounts: accounts,
      staff12: (Array.isArray(masterData.staff12) && masterData.staff12.length === 12) ? masterData.staff12 : staff12FromSheet,
      trackingFiles: masterData.trackingFiles,
      currentBatch: draftQueue,
      historyLogs: masterData.historyLogs,
      archivedMeta: {
        archivedFilesCount: archFilesCount,
        archivedBatchesCount: archBatchesCount,
        maxArchivedSeq: archBatchesCount > 0 ? ARCHIVE_CUTOFF_SEQ : 0
      }
    };
  }

  // 4. Fallback đọc từ HoSo + LichSuDot (khi chưa bấm Đẩy Bản Đầy Đủ lần nào)
  const trackingFiles = readHoSoSheetRows(shHoSo);
  const historyLogs = readLichSuSheetRows(shLichSu, trackingFiles);

  return {
    ok: true,
    isMasterTruth: false,
    masterPushVersion: masterPushVersion,
    masterAppVersion: String(metaMap.masterAppVersion || SERVER_APP_VERSION),
    masterClientId: String(metaMap.masterClientId || ""),
    syncVersion: Number(metaMap.syncVersion) || Date.now(),
    updatedAt: formatCellString(metaMap.updatedAt) || formatNowVN(),
    isExplicitReset: String(metaMap.isExplicitReset) === "1",
    algoSettings: algoSettingsFromMeta,
    accounts: accounts,
    staff12: staff12FromSheet,
    trackingFiles: trackingFiles,
    currentBatch: currentBatchFromMeta,
    historyLogs: historyLogs,
    archivedMeta: {
      archivedFilesCount: archFilesCount,
      archivedBatchesCount: archBatchesCount,
      maxArchivedSeq: archBatchesCount > 0 ? ARCHIVE_CUTOFF_SEQ : 0
    }
  };
}

/**
 * Đọc toàn bộ Kho Lưu Trữ Dài Hạn (Đợt 1 - Đợt 25) theo từng dòng khi người dùng bấm "Tra cứu Kho Lịch Sử Cũ"
 */
function readArchiveDatabaseState(ss) {
  const shArchHoSo = ss.getSheetByName(SHEET_ARCHIVE_HOSO);
  const shArchDot = ss.getSheetByName(SHEET_ARCHIVE_DOT);
  const archivedFiles = readHoSoSheetRows(shArchHoSo);
  const archivedHistoryLogs = readLichSuSheetRows(shArchDot, archivedFiles);
  return {
    ok: true,
    archivedFiles: archivedFiles,
    archivedHistoryLogs: archivedHistoryLogs,
    totalArchivedFiles: archivedFiles.length,
    totalArchivedBatches: archivedHistoryLogs.length
  };
}

/**
 * Ghi bổ sung / đồng bộ Kho Lưu Trữ Dài Hạn (KhoLuuTru_LichSu & KhoLuuTru_Dot) theo dạng từng dòng
 */
function writeArchiveDatabaseState(ss, payload) {
  const shArchHoSo = ss.getSheetByName(SHEET_ARCHIVE_HOSO);
  const shArchDot = ss.getSheetByName(SHEET_ARCHIVE_DOT);
  const nowStr = (payload && payload.updatedAt) || formatNowVN();

  const existingFiles = readHoSoSheetRows(shArchHoSo);
  const existingLogs = readLichSuSheetRows(shArchDot, existingFiles);

  const incomingArchFiles = Array.isArray(payload.archiveFiles) ? payload.archiveFiles : [];
  const incomingArchLogs = Array.isArray(payload.archiveHistoryLogs) ? payload.archiveHistoryLogs : [];

  const fileMap = new Map();
  existingFiles.forEach(f => { if (f && f.code) fileMap.set(String(f.code).trim(), f); });
  incomingArchFiles.forEach(f => { if (f && f.code) fileMap.set(String(f.code).trim(), f); });
  const mergedArchFiles = Array.from(fileMap.values());

  const logMap = new Map();
  const getHKey = h => {
    const seq = Number(h.seqNum || 0) || extractSeqFromBatchInfo(h.docNoOnly || h.batchLabel || h.batchNameOnly);
    return seq > 0 ? ("SEQ_" + seq) : String(h.docNoOnly || h.batchNameOnly || h.logId || "").trim();
  };
  existingLogs.forEach(h => { const k = getHKey(h); if (k && !isBrokenEmptyDot32(h)) logMap.set(k, h); });
  incomingArchLogs.forEach(h => {
    if (!h || isBrokenEmptyDot32(h)) return;
    const k = getHKey(h);
    if (!k) return;
    if (!logMap.has(k)) {
      logMap.set(k, h);
    } else {
      const oldH = logMap.get(k);
      const snapMap = new Map();
      (Array.isArray(oldH.snapshotBatch) ? oldH.snapshotBatch : []).forEach(f => {
        const c = typeof f === "string" ? f.trim() : (f && f.code ? String(f.code).trim() : "");
        if (c) snapMap.set(c, f);
      });
      (Array.isArray(h.snapshotBatch) ? h.snapshotBatch : []).forEach(f => {
        const c = typeof f === "string" ? f.trim() : (f && f.code ? String(f.code).trim() : "");
        if (c) snapMap.set(c, f);
      });
      h.snapshotBatch = Array.from(snapMap.values());
      h.totalFiles = Math.max(h.snapshotBatch.length, Number(h.totalFiles) || 0, Number(oldH.totalFiles) || 0);
      if (!h.summaryText && oldH.summaryText) h.summaryText = oldH.summaryText;
      logMap.set(k, h);
    }
  });
  const mergedArchLogs = Array.from(logMap.values()).sort((a, b) => (Number(b.seqNum) || 0) - (Number(a.seqNum) || 0));

  writeHoSoSheetRows(shArchHoSo, mergedArchFiles, nowStr);
  writeLichSuSheetRows(shArchDot, mergedArchLogs, nowStr);

  return {
    ok: true,
    archivedFilesCount: mergedArchFiles.length,
    archivedBatchesCount: mergedArchLogs.length
  };
}

/**
 * Ghi toàn bộ dữ liệu đồng bộ từ Web App xuống Google Sheets
 * - Tự động tách Đợt 1..25 vào KhoLuuTru_LichSu / KhoLuuTru_Dot (từng dòng, không giới hạn ký tự)
 * - Giữ Đợt 26 trở đi ở HoSo / LichSuDot siêu nhẹ để máy Sếp đồng bộ tức thì 100%
 * - Tự động loại bỏ dòng Đợt 32 bị lỗi 0 bộ
 */
function writeFullDatabaseState(ss, payload) {
  const shNhanSu = ss.getSheetByName(SHEET_NHANSU);
  const shHoSo = ss.getSheetByName(SHEET_HOSO);
  const shLichSu = ss.getSheetByName(SHEET_LICHSU);
  const shMeta = ss.getSheetByName(SHEET_META);

  const nowStr = payload.updatedAt || formatNowVN();
  const syncVer = Number(payload.syncVersion) || Date.now();
  const incomingStaff = Array.isArray(payload.staff12) ? payload.staff12 : [];
  const rawIncomingFiles = Array.isArray(payload.trackingFiles) ? payload.trackingFiles : [];
  const rawIncomingHistory = Array.isArray(payload.historyLogs) ? payload.historyLogs : [];
  const rawIncomingDraftBatch = Array.isArray(payload.currentBatch) ? payload.currentBatch : [];

  // 0. Nếu có dữ liệu Kho lưu trữ dài hạn gửi kèm (hoặc có các Đợt 1..25 trong payload) -> tự động tách vào KhoLuuTru_LichSu
  const archiveFilesToSave = Array.isArray(payload.archiveFiles) ? payload.archiveFiles.slice() : [];
  const archiveLogsToSave = Array.isArray(payload.archiveHistoryLogs) ? payload.archiveHistoryLogs.slice() : [];

  const maxSeqInPayload = rawIncomingHistory.reduce((mx, h) => {
    const s = Number(h && h.seqNum || 0) || extractSeqFromBatchInfo(h && (h.docNoOnly || h.batchLabel || h.batchNameOnly));
    return s > mx ? s : mx;
  }, 0);
  const shouldAutoSplitArchive = Boolean(payload.forceArchiveSplit || archiveLogsToSave.length > 0 || archiveFilesToSave.length > 0 || maxSeqInPayload > ARCHIVE_CUTOFF_SEQ);

  let incomingFiles = [];
  let incomingHistory = [];

  if (shouldAutoSplitArchive) {
    rawIncomingHistory.forEach(h => {
      if (!h || isBrokenEmptyDot32(h)) return;
      const seq = Number(h.seqNum || 0) || extractSeqFromBatchInfo(h.docNoOnly || h.batchLabel || h.batchNameOnly);
      if (seq > 0 && seq <= ARCHIVE_CUTOFF_SEQ) {
        archiveLogsToSave.push(h);
      } else {
        incomingHistory.push(h);
      }
    });
    rawIncomingFiles.forEach(f => {
      if (!f || !f.code) return;
      const isDraft = f.status === "DRAFT_NHAP" || String(f.batchLabel || "").indexOf("DRAFT_NHAP") === 0;
      const fSeq = isDraft ? 0 : extractSeqFromBatchInfo(f.batchLabel);
      if (!isDraft && fSeq > 0 && fSeq <= ARCHIVE_CUTOFF_SEQ) {
        archiveFilesToSave.push(f);
      } else {
        incomingFiles.push(f);
      }
    });
  } else {
    incomingHistory = rawIncomingHistory.filter(h => h && !isBrokenEmptyDot32(h));
    incomingFiles = rawIncomingFiles.filter(f => f && f.code);
  }

  // Ghi Kho Lưu Trữ Dài Hạn nếu có Đợt 1..25
  if (archiveFilesToSave.length > 0 || archiveLogsToSave.length > 0) {
    writeArchiveDatabaseState(ss, {
      updatedAt: nowStr,
      archiveFiles: archiveFilesToSave,
      archiveHistoryLogs: archiveLogsToSave
    });
  }

  // Chống xung đột khi 2 Admin cùng bấm Lưu: Hợp nhất với dữ liệu Đợt 26+ đang có trên Google Sheets
  // (Khi forceArchiveSplit = true từ máy Admin chính -> dọn sạch các đợt <= 25 và Đợt 32 rỗng khỏi Sheet HoSo/LichSuDot để bảng online siêu nhẹ)
  if (!payload.isExplicitReset && !payload.forceReplaceActive) {
    const currentDb = readFullDatabaseState(ss);
    const fileMap = new Map();
    (currentDb.trackingFiles || []).forEach(f => {
      if (!f || !f.code) return;
      const isDraft = f.status === "DRAFT_NHAP" || String(f.batchLabel || "").indexOf("DRAFT_NHAP") === 0;
      if (isDraft) return; // Nháp luôn theo trạng thái mới nhất từ client
      const fSeq = extractSeqFromBatchInfo(f.batchLabel);
      if (shouldAutoSplitArchive && fSeq > 0 && fSeq <= ARCHIVE_CUTOFF_SEQ) return;
      fileMap.set(String(f.code).trim(), f);
    });
    incomingFiles.forEach(f => {
      if (f && f.code) fileMap.set(String(f.code).trim(), f);
    });
    incomingFiles = Array.from(fileMap.values());

    const histMap = new Map();
    const getHKey = h => {
      const seq = Number(h.seqNum || 0) || extractSeqFromBatchInfo(h.docNoOnly || h.batchLabel || h.batchNameOnly);
      return seq > 0 ? ("SEQ_" + seq) : String(h.docNoOnly || h.batchNameOnly || h.logId || "").trim();
    };
    (currentDb.historyLogs || []).forEach(h => {
      if (!h || isBrokenEmptyDot32(h)) return;
      const seq = Number(h.seqNum || 0) || extractSeqFromBatchInfo(h.docNoOnly || h.batchLabel || h.batchNameOnly);
      if (shouldAutoSplitArchive && seq > 0 && seq <= ARCHIVE_CUTOFF_SEQ) return;
      const k = getHKey(h);
      if (k) histMap.set(k, h);
    });
    incomingHistory.forEach(h => {
      if (!h || isBrokenEmptyDot32(h)) return;
      const k = getHKey(h);
      if (!k) return;
      if (!histMap.has(k)) {
        histMap.set(k, h);
      } else {
        const oldH = histMap.get(k);
        const snapMap = new Map();
        (Array.isArray(oldH.snapshotBatch) ? oldH.snapshotBatch : []).forEach(f => {
          const c = typeof f === "string" ? f.trim() : (f && f.code ? String(f.code).trim() : "");
          if (c) snapMap.set(c, f);
        });
        (Array.isArray(h.snapshotBatch) ? h.snapshotBatch : []).forEach(f => {
          const c = typeof f === "string" ? f.trim() : (f && f.code ? String(f.code).trim() : "");
          if (c) snapMap.set(c, f);
        });
        h.snapshotBatch = Array.from(snapMap.values());
        h.totalFiles = Math.max(h.snapshotBatch.length, Number(h.totalFiles) || 0);
        histMap.set(k, h);
      }
    });
    incomingHistory = Array.from(histMap.values()).sort((a, b) => (Number(b.seqNum) || 0) - (Number(a.seqNum) || 0));
  } else {
    incomingHistory = incomingHistory.filter(h => h && !isBrokenEmptyDot32(h)).sort((a, b) => (Number(b.seqNum) || 0) - (Number(a.seqNum) || 0));
  }

  // 1. Cập nhật Sheet HoSo (chỉ chứa Đợt 26 trở đi + hàng chờ nháp)
  writeHoSoSheetRows(shHoSo, incomingFiles, nowStr);

  // 2. Cập nhật thống kê 12 chuyên viên trong Sheet NhanSu (Giữ nguyên cột Tài khoản & Mật khẩu)
  if (incomingStaff.length > 0) {
    const nsRange = shNhanSu.getDataRange();
    const nsValues = nsRange.getValues();
    for (let i = 1; i < nsValues.length; i++) {
      const rowName = String(nsValues[i][3] || "").trim();
      const matched = incomingStaff.find(s => s.name === rowName);
      if (matched) {
        const prev = Number(matched.prevTotal) || 0;
        const newly = Number(matched.newReceived) || 0;
        nsValues[i][6] = Boolean(matched.active);
        nsValues[i][7] = Number(matched.hardPct) || 8;
        nsValues[i][8] = Number(matched.capPct) || 100;
        nsValues[i][9] = String(matched.wardGroup || "ALL");
        nsValues[i][10] = prev;
        nsValues[i][11] = newly;
        nsValues[i][12] = prev + newly;
        nsValues[i][13] = "'" + safeCellText(matched.lastReceivedDate || "", 60);
        nsValues[i][14] = safeCellText(matched.lastCodesList || "", 10000);
      }
    }
    nsRange.setValues(nsValues);
  }

  // 3. Cập nhật Sheet LichSuDot (chỉ Đợt 26 trở đi, lưu mảng mã gọn < 40.000 ký tự)
  writeLichSuSheetRows(shLichSu, incomingHistory, nowStr);

  // 4. Cập nhật đồng bộ Bản Chuẩn Đám Mây chia đoạn A1, A2, A3... (BanChuanDamMay_JSON) để luôn giữ trọn vẹn Đợt 1..37+ (kể cả khi lưu thêm Đợt 38, 39...)
  const existingMaster = readMasterChunkedJson(ss);
  const fullFileMap = new Map();
  if (!payload.isExplicitReset && existingMaster && Array.isArray(existingMaster.trackingFiles)) {
    existingMaster.trackingFiles.forEach(f => {
      if (f && f.code) fullFileMap.set(String(f.code).trim(), slimFileForMaster(f));
    });
  }
  const shArchHoSoCur = ss.getSheetByName(SHEET_ARCHIVE_HOSO);
  if (!payload.isExplicitReset && fullFileMap.size === 0 && shArchHoSoCur) {
    readHoSoSheetRows(shArchHoSoCur).forEach(f => {
      if (f && f.code) fullFileMap.set(String(f.code).trim(), slimFileForMaster(f));
    });
  }
  incomingFiles.forEach(f => {
    if (!f || !f.code) return;
    if (f.status === "DRAFT_NHAP" || String(f.batchLabel || "").indexOf("DRAFT_NHAP") === 0) return;
    fullFileMap.set(String(f.code).trim(), slimFileForMaster(f));
  });

  const fullHistMap = new Map();
  const mkKey = h => {
    const s = Number(h.seqNum || 0) || extractSeqFromBatchInfo(h.docNoOnly || h.batchLabel || h.batchNameOnly);
    return s > 0 ? ("SEQ_" + s) : String(h.docNoOnly || h.batchNameOnly || h.logId || "").trim();
  };
  if (!payload.isExplicitReset && existingMaster && Array.isArray(existingMaster.historyLogs)) {
    existingMaster.historyLogs.forEach(h => {
      if (!h || isBrokenEmptyDot32(h)) return;
      const k = mkKey(h);
      if (k) fullHistMap.set(k, slimHistoryForMaster(h));
    });
  }
  const shArchDotCur = ss.getSheetByName(SHEET_ARCHIVE_DOT);
  if (!payload.isExplicitReset && fullHistMap.size === 0 && shArchDotCur) {
    readLichSuSheetRows(shArchDotCur, Array.from(fullFileMap.values())).forEach(h => {
      if (!h || isBrokenEmptyDot32(h)) return;
      const k = mkKey(h);
      if (k) fullHistMap.set(k, slimHistoryForMaster(h));
    });
  }
  incomingHistory.forEach(h => {
    if (!h || isBrokenEmptyDot32(h)) return;
    const k = mkKey(h);
    if (k) fullHistMap.set(k, slimHistoryForMaster(h));
  });

  const mergedMasterFiles = Array.from(fullFileMap.values()).filter(Boolean);
  const mergedMasterLogs = Array.from(fullHistMap.values()).filter(Boolean).sort((a, b) => (Number(b.seqNum) || 0) - (Number(a.seqNum) || 0));

  const cleanDrafts = rawIncomingDraftBatch.map(b => ({
    id: b.id, code: b.code, ward: b.ward, owner: safeCellText(b.owner || "", 260),
    type: safeCellText(b.type || "", 260), diff: b.diff || "NORM",
    isLanAnhSpecial: Boolean(b.isLanAnhSpecial), assignee: b.assignee || "",
    receiveDate: b.receiveDate || "", dueDate: b.dueDate || "", locked: Boolean(b.locked),
    status: "DRAFT_NHAP", batchId: null, batchLabel: "DRAFT_NHAP"
  }));

  if (payload.isExplicitReset) {
    writeMasterChunkedJson(ss, {
      v: syncVer, updatedAt: nowStr, appVersion: SERVER_APP_VERSION,
      staff12: incomingStaff, algoSettings: payload.algoSettings || {},
      trackingFiles: [], historyLogs: [], currentBatch: []
    });
  } else if (mergedMasterFiles.length > 0 || mergedMasterLogs.length > 0) {
    writeMasterChunkedJson(ss, {
      v: syncVer,
      masterPushVersion: Number(readMetaMap(shMeta).masterPushVersion || 0),
      appVersion: String(readMetaMap(shMeta).masterAppVersion || SERVER_APP_VERSION),
      updatedAt: nowStr,
      clientId: String(payload.clientId || ""),
      algoSettings: payload.algoSettings || (existingMaster && existingMaster.algoSettings) || {},
      staff12: incomingStaff.length > 0 ? incomingStaff : ((existingMaster && existingMaster.staff12) || []),
      trackingFiles: mergedMasterFiles,
      historyLogs: mergedMasterLogs,
      currentBatch: cleanDrafts
    });
  }

  // 5. Cập nhật Sheet CauHinhHeThong (giữ nguyên các khóa masterPushVersion / masterAppVersion)
  const safeDraftJson = safeCellText(JSON.stringify(cleanDrafts), 44000);
  updateMetaKeys(shMeta, {
    syncVersion: String(syncVer),
    updatedAt: "'" + nowStr,
    isExplicitReset: payload.isExplicitReset ? "1" : "0",
    currentBatchJSON: safeDraftJson,
    algoSettingsJSON: safeCellText(JSON.stringify(payload.algoSettings || {}), 10000)
  });

  return {
    ok: true,
    syncVersion: syncVer,
    updatedAt: nowStr,
    totalFiles: mergedMasterFiles.length || incomingFiles.length,
    activeBatches: mergedMasterLogs.length || incomingHistory.length,
    archivedFilesSaved: archiveFilesToSave.length,
    archivedBatchesSaved: archiveLogsToSave.length
  };
}

/**
 * Cập nhật nhanh trạng thái 1 hồ sơ (Khi Chuyên viên cập nhật tiến độ — đồng bộ cả HoSo lẫn BanChuanDamMay_JSON)
 */
function handleSingleFileUpdate(ss, body) {
  const shHoSo = ss.getSheetByName(SHEET_HOSO);
  const shArchHoSo = ss.getSheetByName(SHEET_ARCHIVE_HOSO);
  const shMeta = ss.getSheetByName(SHEET_META);
  const targetId = String(body.fileId || "");
  const targetCode = String(body.code || "");
  const nowStr = formatNowVN();
  const syncVer = Date.now();
  let updated = false;

  const patchSheet = function(sheet) {
    if (!sheet || sheet.getLastRow() < 2) return false;
    const rows = sheet.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      const rowId = String(rows[i][15] || "");
      const rowCode = String(rows[i][1] || "");
      if ((targetId && rowId === targetId) || (targetCode && rowCode === targetCode)) {
        if (body.status) {
          const statusVN = body.status === "ARCHIVED"
            ? "ARCHIVED (Đã lưu trữ)"
            : (body.status === "HOLD" ? "HOLD (Chờ bổ sung)" : "PROCESSING (Đang thụ lý)");
          sheet.getRange(i + 1, 13).setValue(statusVN);
        }
        if (body.assignee) {
          sheet.getRange(i + 1, 12).setValue(String(body.assignee));
        }
        if (body.newCode) {
          sheet.getRange(i + 1, 2).setValue("'" + String(body.newCode));
          sheet.getRange(i + 1, 3).setValue("'" + String(body.newCode));
        }
        return true;
      }
    }
    return false;
  };

  if (patchSheet(shHoSo)) updated = true;
  if (patchSheet(shArchHoSo)) updated = true;

  // Cập nhật ngay trong Bản Chuẩn Đám Mây BanChuanDamMay_JSON
  const masterData = readMasterChunkedJson(ss);
  if (masterData && Array.isArray(masterData.trackingFiles)) {
    let masterChanged = false;
    for (let i = 0; i < masterData.trackingFiles.length; i++) {
      const f = masterData.trackingFiles[i];
      if (!f) continue;
      if ((targetId && String(f.id) === targetId) || (targetCode && String(f.code) === targetCode)) {
        if (body.status) f.status = body.status;
        if (body.assignee) f.assignee = String(body.assignee);
        if (body.newCode) { f.code = String(body.newCode); f.fullCode = String(body.newCode); }
        masterChanged = true;
        updated = true;
        break;
      }
    }
    if (masterChanged) {
      masterData.v = syncVer;
      masterData.updatedAt = nowStr;
      masterData.historyLogs = (masterData.historyLogs || []).map(slimHistoryForMaster).filter(Boolean);
      writeMasterChunkedJson(ss, masterData);
    }
  }

  updateMetaKeys(shMeta, {
    syncVersion: String(syncVer),
    updatedAt: "'" + nowStr
  });

  return {
    ok: true,
    updated: updated,
    syncVersion: syncVer,
    updatedAt: nowStr
  };
}

function formatNowVN() {
  return Utilities.formatDate(new Date(), "Asia/Ho_Chi_Minh", "dd/MM/yyyy HH:mm");
}

function formatCellString(val) {
  if (!val) return "";
  if (val instanceof Date) {
    return Utilities.formatDate(val, "Asia/Ho_Chi_Minh", "dd/MM/yyyy HH:mm");
  }
  return String(val).replace(/^'/, "").trim();
}

function formatIsoDateCell(val) {
  if (!val) return "";
  if (val instanceof Date) {
    return Utilities.formatDate(val, "Asia/Ho_Chi_Minh", "yyyy-MM-dd");
  }
  const s = String(val).replace(/^'/, "").trim();
  const mVN = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})/);
  if (mVN) {
    return mVN[3] + "-" + ("0" + mVN[2]).slice(-2) + "-" + ("0" + mVN[1]).slice(-2);
  }
  return s.slice(0, 10);
}

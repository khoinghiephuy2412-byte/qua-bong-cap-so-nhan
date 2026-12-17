/**
 * Google Apps Script — Theo dõi tiến độ Quả Bóng Cấp Số Nhân & Trò Chơi Bóng Nảy Lên (Toán 11)
 * Cài đặt:
 *   1. Mở sheet.new
 *   2. Tiện ích mở rộng -> Apps Script -> xóa mã mẫu -> dán toàn bộ mã này và Lưu
 *   3. Triển khai -> Tùy chọn triển khai mới -> Ứng dụng web -> Quyền truy cập: Bất kỳ ai (Anyone)
 *   4. Sao chép URL Web App (/exec) dán vào Bảng giáo viên (?gv=1)
 */
const SHEET_NAME = "TienDo_QuaBong_CSN";
const TEACHER_PIN = "2412";

const HEADERS = [
  "studentId",
  "Họ và tên",
  "Lớp",
  "Hoàn thành",
  "Tổng mục",
  "Tiến độ (%)",
  "Lần thả bóng",
  "Lần nhảy Bungee",
  "Đề mẫu đã thử",
  "Lượt chơi Game",
  "Điểm game cao nhất",
  "Độ cao cao nhất (m)",
  "Thời gian học (giây)",
  "Trạng thái",
  "Cập nhật lúc",
  "Chi tiết JSON"
];

function getOrCreateSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(HEADERS);
    sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight("bold").setBackground("#e2e8f0");
    sheet.setFrozenRows(1);
  } else if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight("bold").setBackground("#e2e8f0");
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : "{}";
    const data = JSON.parse(raw);
    if (!data || !data.studentId) {
      return jsonOut_({ ok: false, error: "missing studentId" });
    }

    const sheet = getOrCreateSheet_();
    const lastRow = sheet.getLastRow();
    let targetRow = -1;
    if (lastRow >= 2) {
      const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
      for (let i = 0; i < ids.length; i++) {
        if (String(ids[i][0]) === String(data.studentId)) {
          targetRow = i + 2;
          break;
        }
      }
    }

    const done = Number(data.done || 0);
    const total = Number(data.total || 8);
    const pct = total > 0 ? Math.round((done / total) * 100) : 0;
    const presetsList = Array.isArray(data.presetsTried) ? data.presetsTried : [];
    const detail = {
      milestones: data.milestones || {},
      presetsTried: presetsList,
      latexCopied: Number(data.latexCopied || 0),
      joinedAt: Number(data.joinedAt || Date.now()),
      lastActive: Number(data.lastActive || Date.now()),
      appId: data.appId || "qbsn-toan11-2627"
    };

    const row = [
      String(data.studentId),
      String(data.name || "Chưa nhập tên"),
      String(data.klass || ""),
      done,
      total,
      pct,
      Number(data.simRuns || 0),
      Number(data.bungeeRuns || 0),
      presetsList.length,
      Number(data.gamePlays || 0),
      Number(data.gameBest || 0),
      Number(data.gameMaxHeight || 0),
      Number(data.activeSeconds || 0),
      String(data.status || "Đang trải nghiệm"),
      new Date().toLocaleString("vi-VN", { timeZone: "Asia/Ho_Chi_Minh" }),
      JSON.stringify(detail)
    ];

    if (targetRow > 0) {
      sheet.getRange(targetRow, 1, 1, HEADERS.length).setValues([row]);
    } else {
      sheet.appendRow(row);
    }
    return jsonOut_({ ok: true, updatedAt: Date.now() });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

function doGet(e) {
  try {
    const params = (e && e.parameter) ? e.parameter : {};
    if (params.pin !== TEACHER_PIN) {
      return jsonOut_({ ok: false, error: "Invalid teacher PIN" });
    }
    const sheet = getOrCreateSheet_();
    const lastRow = sheet.getLastRow();
    const rows = [];
    if (lastRow >= 2) {
      const vals = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();
      for (let i = 0; i < vals.length; i++) {
        const r = vals[i];
        let detail = {};
        try { detail = JSON.parse(r[15] || "{}"); } catch (_) {}
        rows.push({
          studentId: String(r[0]),
          name: String(r[1]),
          klass: String(r[2]),
          done: Number(r[3] || 0),
          total: Number(r[4] || 8),
          pct: Number(r[5] || 0),
          simRuns: Number(r[6] || 0),
          bungeeRuns: Number(r[7] || 0),
          presetsCount: Number(r[8] || 0),
          gamePlays: Number(r[9] || 0),
          gameBest: Number(r[10] || 0),
          gameMaxHeight: Number(r[11] || 0),
          activeSeconds: Number(r[12] || 0),
          status: String(r[13] || ""),
          updatedText: String(r[14] || ""),
          milestones: detail.milestones || {},
          presetsTried: Array.isArray(detail.presetsTried) ? detail.presetsTried : [],
          latexCopied: Number(detail.latexCopied || 0),
          joinedAt: Number(detail.joinedAt || 0),
          lastActive: Number(detail.lastActive || 0)
        });
      }
    }
    return jsonOut_({ ok: true, count: rows.length, students: rows });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err) });
  }
}

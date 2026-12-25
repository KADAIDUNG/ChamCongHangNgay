/**
 * Phần mềm Chấm Công & Quản Lý Nhân Sự Kho
 * Tích hợp trực tiếp 2 chiều với Google Sheet (NhanSu, ChamCong, TongHop)
 */

const SHEET_NHAN_SU = 'NhanSu';
const SHEET_CHAM_CONG = 'ChamCong';
const SHEET_TONG_HOP = 'TongHop';
const TIMEZONE = 'Asia/Ho_Chi_Minh';

/**
 * Xử lý HTTP GET:
 * - Nếu có ?action=getInitialData -> trả JSON API cho GitHub Pages / Mobile PWA
 * - Nếu không có action -> phục vụ giao diện Index.html (nếu có), hoặc trả JSON trạng thái API
 */
function doGet(e) {
  const action = e && e.parameter && e.parameter.action ? String(e.parameter.action) : '';
  if (action === 'getInitialData') {
    try {
      return jsonResponse_(getInitialData());
    } catch (err) {
      return jsonResponse_({ ok: false, error: err && err.message ? err.message : String(err) });
    }
  }
  if (action === 'ping') {
    return jsonResponse_({ ok: true, service: 'ChamCongHangNgay API' });
  }

  try {
    return HtmlService.createHtmlOutputFromFile('Index')
      .setTitle('Chấm Công & Nhân Sự Kho')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  } catch (err) {
    return jsonResponse_({
      ok: true,
      service: 'ChamCongHangNgay API',
      message: 'API dang hoat dong. Ket noi tu GitHub Pages bang URL Web App nay.'
    });
  }
}

/**
 * Xử lý HTTP POST (dùng Content-Type: text/plain để tránh CORS preflight từ GitHub Pages)
 */
function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const body = JSON.parse(raw);
    const action = String(body.action || '');
    let result;

    if (action === 'getInitialData') {
      result = getInitialData();
    } else if (action === 'saveDailyAttendance') {
      result = saveDailyAttendance(body.dateIso, body.records);
    } else if (action === 'saveEmployee') {
      result = saveEmployee(body.emp);
    } else if (action === 'normalizeNotesColumn') {
      result = normalizeNotesColumn();
    } else {
      throw new Error('Action không hợp lệ: ' + action);
    }

    return jsonResponse_(result);
  } catch (err) {
    return jsonResponse_({
      ok: false,
      error: err && err.message ? err.message : String(err)
    });
  }
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Thêm menu thao tác nhanh trực tiếp trên thanh công cụ Google Sheets
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('📋 Chấm Công Kho')
    .addItem('Mở phần mềm chấm công', 'openAppDialog')
    .addSeparator()
    .addItem('Chuẩn hóa cột Ghi chú (G → F)', 'normalizeNotesColumnUi')
    .addToUi();
}

/**
 * Mở giao diện phần mềm dạng cửa sổ lớn ngay trong Google Sheets
 */
function openAppDialog() {
  const html = HtmlService.createHtmlOutputFromFile('Index')
    .setWidth(1200)
    .setHeight(760);
  SpreadsheetApp.getUi().showModalDialog(html, 'Phần mềm Chấm Công & Nhân Sự Kho');
}

/**
 * Tải toàn bộ dữ liệu NhanSu và ChamCong cho giao diện
 */
function getInitialData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const nsSheet = ss.getSheetByName(SHEET_NHAN_SU);
  const ccSheet = ss.getSheetByName(SHEET_CHAM_CONG);

  if (!nsSheet || !ccSheet) {
    throw new Error('Không tìm thấy tab "NhanSu" hoặc "ChamCong" trong Google Sheet.');
  }

  // 1. Đọc danh sách nhân sự
  const employees = [];
  const nsLastRow = getTrueLastRow_(nsSheet, 2);
  if (nsLastRow >= 2) {
    const nsCols = Math.max(9, nsSheet.getLastColumn());
    const nsValues = nsSheet.getRange(2, 1, nsLastRow - 1, nsCols).getValues();
    const nsDisplay = nsSheet.getRange(2, 1, nsLastRow - 1, nsCols).getDisplayValues();

    for (let i = 0; i < nsValues.length; i++) {
      const maNV = String(nsDisplay[i][0] || nsValues[i][0] || '').trim();
      const hoTen = String(nsDisplay[i][1] || '').trim();
      if (!maNV && !hoTen) continue;

      employees.push({
        rowIndex: i + 2,
        maNV: maNV,
        hoTen: hoTen,
        phongBan: String(nsDisplay[i][2] || '').trim(),
        chucVu: String(nsDisplay[i][3] || '').trim(),
        sdt: String(nsDisplay[i][4] || '').trim(),
        email: String(nsDisplay[i][5] || '').trim(),
        ngayVaoLam: formatDateIso_(nsValues[i][6], nsDisplay[i][6]),
        trangThai: String(nsDisplay[i][7] || 'Đang làm').trim(),
        ghiChu: String(nsDisplay[i][8] || '').trim()
      });
    }
  }

  // Tạo map nhanh Mã NV -> Họ tên dự phòng
  const empNameMap = {};
  employees.forEach(function (e) {
    empNameMap[e.maNV] = e.hoTen;
  });

  // 2. Đọc dữ liệu chấm công (bỏ qua dòng trống sinh bởi ARRAYFORMULA cột C)
  const attendance = [];
  const ccLastRow = getTrueLastRow_(ccSheet, 2);
  if (ccLastRow >= 2) {
    const ccCols = Math.min(ccSheet.getMaxColumns(), Math.max(6, ccSheet.getLastColumn()));
    const ccValues = ccSheet.getRange(2, 1, ccLastRow - 1, ccCols).getValues();
    const ccDisplay = ccSheet.getRange(2, 1, ccLastRow - 1, ccCols).getDisplayValues();

    for (let i = 0; i < ccValues.length; i++) {
      const dateIso = formatDateIso_(ccValues[i][0], ccDisplay[i][0]);
      const maNV = String(ccDisplay[i][1] || ccValues[i][1] || '').trim();
      if (!dateIso || !maNV) continue;

      const noteF = String(ccDisplay[i][5] || '').trim();
      const noteG = ccCols >= 7 ? String(ccDisplay[i][6] || '').trim() : '';
      const mergedNote = noteF && noteG && noteF !== noteG
        ? noteF + ' | ' + noteG
        : (noteF || noteG);

      attendance.push({
        rowIndex: i + 2,
        date: dateIso,
        maNV: maNV,
        hoTen: String(ccDisplay[i][2] || empNameMap[maNV] || '').trim(),
        trangThai: String(ccDisplay[i][3] || 'Đi làm').trim(),
        nguoiHoTro: String(ccDisplay[i][4] || '').trim(),
        ghiChu: mergedNote
      });
    }
  }

  return {
    ok: true,
    spreadsheetName: ss.getName(),
    spreadsheetUrl: ss.getUrl(),
    serverDate: Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd'),
    employees: employees,
    attendance: attendance
  };
}

/**
 * Lưu chấm công cho 1 ngày cụ thể (YYYY-MM-DD)
 * - Cập nhật tại chỗ nếu đã có dòng cho (Ngày, Mã NV)
 * - Thêm mới ở cuối nếu chưa có
 * - TUYỆT ĐỐI KHÔNG ghi đè cột C (Họ và tên) để giữ nguyên công thức ARRAYFORMULA VLOOKUP
 * - Ghi chuẩn Ghi chú vào cột F và dọn cột G nếu còn sót
 */
function saveDailyAttendance(dateIso, records) {
  if (!dateIso || !Array.isArray(records) || records.length === 0) {
    throw new Error('Dữ liệu chấm công không hợp lệ.');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const ccSheet = ss.getSheetByName(SHEET_CHAM_CONG);
    const nsSheet = ss.getSheetByName(SHEET_NHAN_SU);
    if (!ccSheet || !nsSheet) {
      throw new Error('Không tìm thấy tab ChamCong hoặc NhanSu.');
    }

    const dateObj = parseIsoDate_(dateIso);
    if (!dateObj) {
      throw new Error('Định dạng ngày không hợp lệ: ' + dateIso);
    }

    // Kiểm tra kiểu dữ liệu Mã NV trong NhanSu để VLOOKUP khớp 100%
    const numericIdSet = getNumericEmployeeIdSet_(nsSheet);

    const lastRow = getTrueLastRow_(ccSheet, 2);
    const hasColG = ccSheet.getMaxColumns() >= 7;
    const writeWidth = hasColG ? 4 : 3;
    const existingRowByMaNV = {};

    if (lastRow >= 2) {
      const existingAB = ccSheet.getRange(2, 1, lastRow - 1, 2).getValues();
      const existingABDisplay = ccSheet.getRange(2, 1, lastRow - 1, 2).getDisplayValues();
      for (let i = 0; i < existingAB.length; i++) {
        const rowDateIso = formatDateIso_(existingAB[i][0], existingABDisplay[i][0]);
        const rowMaNV = String(existingABDisplay[i][1] || existingAB[i][1] || '').trim();
        if (rowDateIso === dateIso && rowMaNV) {
          existingRowByMaNV[rowMaNV] = i + 2;
        }
      }
    }

    const rowsToAppendAB = [];
    const rowsToAppendDEF = [];
    const updates = [];

    records.forEach(function (rec) {
      const maNVStr = String(rec.maNV || '').trim();
      if (!maNVStr) return;

      const trangThai = String(rec.trangThai || 'Đi làm').trim();
      const nguoiHoTro = String(rec.nguoiHoTro || '').trim();
      const ghiChu = String(rec.ghiChu || '').trim();
      const defRow = hasColG ? [trangThai, nguoiHoTro, ghiChu, ''] : [trangThai, nguoiHoTro, ghiChu];

      const existingRow = existingRowByMaNV[maNVStr];
      if (existingRow) {
        updates.push({
          row: existingRow,
          values: defRow
        });
      } else {
        const maNVTyped = formatMaNVValue_(maNVStr, numericIdSet);
        rowsToAppendAB.push([dateObj, maNVTyped]);
        rowsToAppendDEF.push(defRow);
      }
    });

    // 1. Cập nhật các dòng đã tồn tại (gom theo nhóm dòng liên tiếp cho nhanh)
    if (updates.length > 0) {
      updates.sort(function (a, b) { return a.row - b.row; });
      let groupStart = updates[0].row;
      let groupRows = [updates[0].values];

      for (let i = 1; i < updates.length; i++) {
        if (updates[i].row === groupStart + groupRows.length) {
          groupRows.push(updates[i].values);
        } else {
          ccSheet.getRange(groupStart, 4, groupRows.length, writeWidth).setValues(groupRows);
          groupStart = updates[i].row;
          groupRows = [updates[i].values];
        }
      }
      ccSheet.getRange(groupStart, 4, groupRows.length, writeWidth).setValues(groupRows);
    }

    // 2. Thêm các dòng mới ngay sau dòng dữ liệu thực cuối cùng (KHÔNG chạm vào cột C)
    if (rowsToAppendAB.length > 0) {
      const startRow = Math.max(2, lastRow + 1);
      const count = rowsToAppendAB.length;

      // Đảm bảo đủ dòng nếu gần giới hạn sheet
      if (startRow + count > ccSheet.getMaxRows()) {
        ccSheet.insertRowsAfter(ccSheet.getMaxRows(), count + 20);
      }

      ccSheet.getRange(startRow, 1, count, 2).setValues(rowsToAppendAB);
      ccSheet.getRange(startRow, 1, count, 1).setNumberFormat('dd/MM/yyyy');
      ccSheet.getRange(startRow, 4, count, writeWidth).setValues(rowsToAppendDEF);
    }

    SpreadsheetApp.flush();

    const data = getInitialData();
    data.savedCount = updates.length + rowsToAppendAB.length;
    data.updatedCount = updates.length;
    data.insertedCount = rowsToAppendAB.length;
    return data;
  } finally {
    lock.releaseLock();
  }
}

/**
 * Thêm mới hoặc cập nhật thông tin nhân viên trong tab NhanSu
 */
function saveEmployee(emp) {
  if (!emp || !String(emp.maNV || '').trim() || !String(emp.hoTen || '').trim()) {
    throw new Error('Mã NV và Họ và tên là bắt buộc.');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const nsSheet = ss.getSheetByName(SHEET_NHAN_SU);
    if (!nsSheet) {
      throw new Error('Không tìm thấy tab NhanSu.');
    }

    const maNVStr = String(emp.maNV).trim();
    const originalMaNV = String(emp.originalMaNV || '').trim();
    const hoTen = String(emp.hoTen).trim().toUpperCase();
    const phongBan = String(emp.phongBan || '').trim();
    const chucVu = String(emp.chucVu || '').trim();
    const sdt = String(emp.sdt || '').trim();
    const email = String(emp.email || '').trim();
    const ngayVaoLamDate = parseIsoDate_(emp.ngayVaoLam) || '';
    const trangThai = String(emp.trangThai || 'Đang làm').trim();
    const ghiChu = String(emp.ghiChu || '').trim();

    const lastRow = getTrueLastRow_(nsSheet, 2);
    let targetRow = -1;
    let duplicateRow = -1;

    if (lastRow >= 2) {
      const idDisplays = nsSheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues();
      for (let i = 0; i < idDisplays.length; i++) {
        const curId = String(idDisplays[i][0] || '').trim();
        if (originalMaNV && curId === originalMaNV) {
          targetRow = i + 2;
        }
        if (curId === maNVStr) {
          duplicateRow = i + 2;
        }
      }
    }

    if (targetRow === -1 && duplicateRow !== -1) {
      throw new Error('Mã nhân viên "' + maNVStr + '" đã tồn tại trong danh sách.');
    }
    if (targetRow !== -1 && duplicateRow !== -1 && duplicateRow !== targetRow) {
      throw new Error('Mã nhân viên "' + maNVStr + '" bị trùng với nhân viên khác.');
    }

    const maNVTyped = /^\d+$/.test(maNVStr) ? Number(maNVStr) : maNVStr;
    const rowValues = [[
      maNVTyped,
      hoTen,
      phongBan,
      chucVu,
      sdt,
      email,
      ngayVaoLamDate,
      trangThai,
      ghiChu
    ]];

    if (targetRow === -1) {
      targetRow = Math.max(2, lastRow + 1);
    }

    // Đặt định dạng text cho cột SĐT trước khi ghi để không mất số 0 đầu
    nsSheet.getRange(targetRow, 5).setNumberFormat('@');
    nsSheet.getRange(targetRow, 1, 1, 9).setValues(rowValues);
    if (ngayVaoLamDate instanceof Date) {
      nsSheet.getRange(targetRow, 7).setNumberFormat('dd/MM/yyyy');
    }

    SpreadsheetApp.flush();
    return getInitialData();
  } finally {
    lock.releaseLock();
  }
}

/**
 * Chuẩn hóa các ô Ghi chú bị lệch từ cột G sang cột F ở tab ChamCong
 */
function normalizeNotesColumn() {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const ccSheet = ss.getSheetByName(SHEET_CHAM_CONG);
    if (!ccSheet) {
      throw new Error('Không tìm thấy tab ChamCong.');
    }

    const lastRow = getTrueLastRow_(ccSheet, 2);
    if (lastRow < 2 || ccSheet.getMaxColumns() < 7) {
      return { ok: true, movedCount: 0 };
    }

    const rangeFG = ccSheet.getRange(2, 6, lastRow - 1, 2);
    const values = rangeFG.getValues();
    let movedCount = 0;

    for (let i = 0; i < values.length; i++) {
      const fVal = String(values[i][0] || '').trim();
      const gVal = String(values[i][1] || '').trim();
      if (gVal) {
        values[i][0] = fVal && fVal !== gVal ? (fVal + ' | ' + gVal) : gVal;
        values[i][1] = '';
        movedCount++;
      }
    }

    if (movedCount > 0) {
      rangeFG.setValues(values);
      SpreadsheetApp.flush();
    }

    return { ok: true, movedCount: movedCount };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Nút menu chuẩn hóa cột Ghi chú có thông báo UI
 */
function normalizeNotesColumnUi() {
  const result = normalizeNotesColumn();
  SpreadsheetApp.getUi().alert(
    result.movedCount > 0
      ? 'Đã chuẩn hóa xong ' + result.movedCount + ' dòng từ cột G sang cột F (Ghi chú).'
      : 'Tất cả dữ liệu cột Ghi chú đã nằm đúng cột F.'
  );
}

/* ======================== HELPER FUNCTIONS ======================== */

/**
 * Tìm dòng cuối cùng thực sự có dữ liệu trong các cột đầu (1..numCols),
 * tránh bị ARRAYFORMULA cột C trả về chuỗi rỗng làm lệch getLastRow().
 */
function getTrueLastRow_(sheet, numCols) {
  const maxRow = sheet.getLastRow();
  if (maxRow < 2) return maxRow;
  const cols = Math.min(numCols || 2, sheet.getMaxColumns());
  const display = sheet.getRange(1, 1, maxRow, cols).getDisplayValues();
  for (let r = display.length - 1; r >= 1; r--) {
    for (let c = 0; c < cols; c++) {
      if (String(display[r][c] || '').trim() !== '') {
        return r + 1;
      }
    }
  }
  return 1;
}

function formatDateIso_(rawVal, displayVal) {
  if (rawVal instanceof Date && !isNaN(rawVal.getTime())) {
    return Utilities.formatDate(rawVal, TIMEZONE, 'yyyy-MM-dd');
  }
  const text = String(displayVal || rawVal || '').trim();
  if (!text) return '';

  // DD/MM/YYYY hoặc D/M/YYYY
  const dmy = text.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})$/);
  if (dmy) {
    const dd = ('0' + dmy[1]).slice(-2);
    const mm = ('0' + dmy[2]).slice(-2);
    return dmy[3] + '-' + mm + '-' + dd;
  }

  // YYYY-MM-DD
  const ymd = text.match(/^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})$/);
  if (ymd) {
    const mm = ('0' + ymd[2]).slice(-2);
    const dd = ('0' + ymd[3]).slice(-2);
    return ymd[1] + '-' + mm + '-' + dd;
  }

  return '';
}

function parseIsoDate_(isoStr) {
  const text = String(isoStr || '').trim();
  if (!text) return null;

  const ymd = text.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (ymd) {
    return new Date(Number(ymd[1]), Number(ymd[2]) - 1, Number(ymd[3]));
  }
  const dmy = text.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (dmy) {
    return new Date(Number(dmy[3]), Number(dmy[2]) - 1, Number(dmy[1]));
  }
  return null;
}

function getNumericEmployeeIdSet_(nsSheet) {
  const set = {};
  const lastRow = nsSheet.getLastRow();
  if (lastRow < 2) return set;

  const vals = nsSheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = 0; i < vals.length; i++) {
    if (typeof vals[i][0] === 'number') {
      set[String(vals[i][0])] = true;
    }
  }
  return set;
}

function formatMaNVValue_(maNVStr, numericIdSet) {
  if (numericIdSet[maNVStr] || /^\d+$/.test(maNVStr)) {
    return Number(maNVStr);
  }
  return maNVStr;
}

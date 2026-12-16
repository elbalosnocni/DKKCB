/**
 * ============================================================
 * KCB - APPS SCRIPT
 * ============================================================
 *
 * Chức năng:
 * 1. Tra cứu dữ liệu: luôn cho phép, kể cả sau khi hết hạn.
 * 2. Đăng ký mới: chỉ cho phép khi chưa hết hạn.
 * 3. Admin login.
 * 4. Cập nhật thời hạn.
 * 5. Xóa từng đăng ký.
 * 6. Xóa toàn bộ đăng ký.
 * 7. Upload DSCNV.
 * 8. Upload Benhvien.
 * 9. Upload DKCu.
 *
 * Cấu trúc sheet hiện tại:
 *
 * DSCNV:
 *   dòng 1: tiêu đề
 *   B = Họ tên
 *   D = Mã NV
 *   F = Bộ phận
 *   G = Chức vụ
 *
 * Benhvien:
 *   từ dòng 4:
 *   B = Tên BV
 *   C = Mã BV
 *   D = Cấp
 *   E = ĐK ban đầu
 *   F = Địa chỉ
 *   G = Ghi chú
 *
 * DKCu:
 *   từ dòng 4:
 *   B = Họ tên
 *   D = KCB cũ
 *
 * DangKyMoi:
 *   A = Thời gian
 *   B = Họ tên
 *   C = Mã NV
 *   D = Bộ phận
 *   E = Chức vụ
 *   F = KCB cũ
 *   G = KCB mới
 *   H = Mã BV mới
 */

// ============================================================
// CONFIG
// ============================================================

const TZ = "Asia/Ho_Chi_Minh";
// DÁN ID Google Spreadsheet vào đây (đoạn giữa /d/ và /edit trong URL).
const SPREADSHEET_ID = "1R_jp5KFj-v8T8A8aFtZJgHqJisbDSKHsLb5QhsjNvQI";
// Để trống để tự dò theo tiêu đề CCCD/Số căn cước; nếu tiêu đề không chuẩn,
// nhập chữ cột, ví dụ "H". Dữ liệu CCCD phải được lưu dạng văn bản.
const DSCNV_CCCD_COLUMN = "C";

function getSpreadsheet_() {
  if (!SPREADSHEET_ID || SPREADSHEET_ID === "PASTE_GOOGLE_SHEET_ID_HERE") {
    throw new Error("Chưa cấu hình SPREADSHEET_ID trong Code.gs.");
  }
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}
function digitsOnly_(v) { return String(v == null ? "" : v).replace(/\D/g, ""); }
function columnToIndex_(letters) {
  let n = 0; String(letters).toUpperCase().split("").forEach(c => n = n * 26 + c.charCodeAt(0) - 64); return n - 1;
}
function getCccdColumn_(headers) {
  if (DSCNV_CCCD_COLUMN) return columnToIndex_(DSCNV_CCCD_COLUMN);
  const keys = ["cccd", "so can cuoc", "so cccd", "can cuoc cong dan", "cmnd/cccd"];
  const norm = v => String(v || "").normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/đ/g,"d").toLowerCase().trim();
  return headers.findIndex(h => keys.some(k => norm(h).includes(k)));
}
function lookupEmployeeByCCCD_(cccd) {
  const id = digitsOnly_(cccd);
  if (!/^\d{12}$/.test(id)) return {success:false,msg:"CCCD phải gồm đúng 12 chữ số."};
  const ss = getSpreadsheet_(), sh = ss.getSheetByName("DSCNV");
  if (!sh || sh.getLastRow() < 2) return {success:false,msg:"Không có dữ liệu DSCNV."};
  const values = sh.getDataRange().getDisplayValues();
  const cccdCol = getCccdColumn_(values[0]);
  if (cccdCol < 0) return {success:false,msg:"Không tìm thấy cột CCCD. Hãy đặt tiêu đề cột là CCCD/Số căn cước hoặc cấu hình DSCNV_CCCD_COLUMN."};
  const matches = [];
  for (let i=1;i<values.length;i++) if (digitsOnly_(values[i][cccdCol]) === id) {
    matches.push({hoten:values[i][1]||"",manv:values[i][3]||"",bophan:values[i][5]||"",chucvu:values[i][7]||""});
  }
  if (matches.length !== 1) return {success:false,msg:matches.length ? "CCCD bị trùng trong DSCNV. Vui lòng liên hệ nhân sự." : "Không tìm thấy nhân viên có CCCD này."};
  const nv = matches[0];
  // Nếu đã đăng ký: vẫn trả thông tin nhân viên và phiếu đăng ký cũ.
  // Việc khóa chỉ áp dụng cho thao tác đăng ký mới, không khóa tra cứu.
  let existingRegistration = null;
  const dk = ss.getSheetByName("DangKyMoi");
  if (dk && dk.getLastRow()>1) {
    const rows=dk.getRange(2,1,dk.getLastRow()-1,Math.max(9,dk.getLastColumn())).getDisplayValues();
    const found = rows.find(r =>
      String(r[2]||"").trim().toUpperCase()===String(nv.manv).trim().toUpperCase() ||
      digitsOnly_(r[8])===id
    );
    if (found) {
      existingRegistration = {
        tg: found[0] || "", hoten: found[1] || nv.hoten,
        manv: found[2] || nv.manv, bophan: found[3] || nv.bophan,
        chucvu: found[4] || nv.chucvu, kcbcu: found[5] || "",
        bvmoi: found[6] || "", mabv: found[7] || ""
      };
    }
  }
  const old = ss.getSheetByName("DKCu"); let kcbcu="Không tìm thấy thông tin cũ (Đăng ký mới)";
  if(old){const a=old.getDataRange().getDisplayValues(); for(let i=3;i<a.length;i++) if(String(a[i][1]||"").trim().toUpperCase()===String(nv.hoten).trim().toUpperCase()){kcbcu=a[i][3]||kcbcu;break;}}
  return {
    success:true,
    employee:nv,
    kcbcu: existingRegistration && existingRegistration.kcbcu ? existingRegistration.kcbcu : kcbcu,
    alreadyRegistered: !!existingRegistration,
    registration: existingRegistration
  };
}


// ============================================================
// GET CONFIG
// ============================================================

function getConfig() {
  const ss = getSpreadsheet_();
  const sheetCfg = ss.getSheetByName("Config");

  let config = {
    thoiHan: "2026-12-31 23:59:00",
    adminUser: "admin",
    adminPass: "123456"
  };

  if (!sheetCfg) {
    return config;
  }

  const rows = sheetCfg.getDataRange().getValues();

  rows.forEach(function(row) {

    const key = row[0]
      ? row[0].toString().trim()
      : "";

    if (key === "ThoiHan" && row[1] !== "") {
      config.thoiHan = row[1];
    }

    if (key === "Username" && row[1] !== "") {
      config.adminUser = row[1].toString().trim();
    }

    if (key === "Password" && row[1] !== "") {
      config.adminPass = row[1].toString().trim();
    }

  });

  return config;
}


// ============================================================
// CHUYỂN THỜI HẠN THÀNH DATE
// ============================================================

function getDeadlineDate(thoiHan) {

  if (thoiHan instanceof Date) {
    return thoiHan;
  }

  if (!thoiHan) {
    return new Date("2099-12-31T23:59:59");
  }

  let str = thoiHan.toString().trim();

  /*
   * Hỗ trợ:
   * 2026-12-31 23:59:00
   * 2026-12-31T23:59:00
   */

  str = str.replace(" ", "T");

  const d = new Date(str);

  if (!isNaN(d.getTime())) {
    return d;
  }

  return new Date("2099-12-31T23:59:59");
}


// ============================================================
// KIỂM TRA ĐANG MỞ ĐĂNG KÝ
// ============================================================

function isRegistrationOpen(thoiHan) {

  const deadline = getDeadlineDate(thoiHan);

  const now = new Date();

  return now.getTime() <= deadline.getTime();
}


// ============================================================
// ĐỊNH DẠNG THỜI GIAN
// ============================================================

function formatDateTime(value) {

  if (!value) {
    return "";
  }

  try {

    const d = value instanceof Date
      ? value
      : new Date(value);

    if (isNaN(d.getTime())) {
      return value.toString();
    }

    return Utilities.formatDate(
      d,
      TZ,
      "dd/MM/yyyy HH:mm:ss"
    );

  } catch (err) {

    return value.toString();

  }
}


// ============================================================
// DO GET
// ============================================================

function doGet(e) {

  try {

    const ss = getSpreadsheet_();

    const config = getConfig();

    // --------------------------------------------------------
    // 1. ĐỌC DANH SÁCH ĐÃ ĐĂNG KÝ
    // --------------------------------------------------------

    const sheetDK =
      ss.getSheetByName("DangKyMoi");

    const daDKSet = new Set();

    if (sheetDK) {

      const dkRows =
        sheetDK.getDataRange().getValues();

      for (let i = 1; i < dkRows.length; i++) {

        if (dkRows[i][2]) {

          const maNV =
            dkRows[i][2]
              .toString()
              .trim()
              .toUpperCase();

          daDKSet.add(maNV);

        }

      }

    }


    // --------------------------------------------------------
    // 2. ĐỌC DKCU
    // --------------------------------------------------------

    const sheetCu =
      ss.getSheetByName("DKCu");

    const dkcu = {};

    if (sheetCu) {

      const cuRows =
        sheetCu.getDataRange().getValues();

      // Bắt đầu từ dòng Excel 4
      for (let i = 3; i < cuRows.length; i++) {

        if (cuRows[i][1]) {

          const key =
            cuRows[i][1]
              .toString()
              .trim()
              .toUpperCase();

          dkcu[key] =
            cuRows[i][3] || "";

        }

      }

    }


    // --------------------------------------------------------
    // 3. ĐỌC DSCNV
    // --------------------------------------------------------

    const sheetNV =
      ss.getSheetByName("DSCNV");

    const dscnv = [];

    if (sheetNV) {

      const nvRows =
        sheetNV.getDataRange().getValues();

      for (let i = 1; i < nvRows.length; i++) {

        if (!nvRows[i][1]) {
          continue;
        }

        const maNV =
          nvRows[i][3]
            ? nvRows[i][3].toString().trim()
            : "";

        const isDaDK =
          daDKSet.has(
            maNV.toUpperCase()
          );

        dscnv.push({

          hoten: nvRows[i][1],

          manv: maNV,

          bophan: nvRows[i][5] || "",

          chucvu: nvRows[i][6] || "",

          daDK: isDaDK

        });

      }

    }


    // --------------------------------------------------------
    // 4. ĐỌC BENHVIEN
    // --------------------------------------------------------

    const sheetBV =
      ss.getSheetByName("Benhvien");

    const benhvien = [];

    if (sheetBV) {

      const bvRows =
        sheetBV.getDataRange().getValues();

      // Bắt đầu từ dòng Excel 4
      for (let i = 3; i < bvRows.length; i++) {

        if (!bvRows[i][1]) {
          continue;
        }

        const ghiChu =
          bvRows[i][6]
            ? bvRows[i][6]
                .toString()
                .toLowerCase()
            : "";

        const isDongCua =
          ghiChu.includes("đóng cửa") ||
          ghiChu.includes("dong cua") ||
          ghiChu.includes("ngung") ||
          ghiChu.includes("ngừng");

        benhvien.push({

          tenbv: bvRows[i][1],

          mabv: bvRows[i][2] || "",

          cap: bvRows[i][3] || "",

          dk_bandau: bvRows[i][4] || "",

          diachi: bvRows[i][5] || "",

          ghichu: bvRows[i][6] || "",

          dongCua: isDongCua

        });

      }

    }


    // --------------------------------------------------------
    // 5. TRẢ DỮ LIỆU
    // --------------------------------------------------------
    //
    // QUAN TRỌNG:
    // Không khóa doGet khi hết hạn.
    //
    // Người dùng vẫn có thể:
    // - tra cứu nhân viên
    // - tra cứu KCB cũ
    // - tra cứu bệnh viện
    //
    // Chỉ API đăng ký mới bị khóa trong doPost().
    // --------------------------------------------------------

    return resJson({

      success: true,

      dkcu: dkcu,

      benhvien: benhvien,

      thoiHan: config.thoiHan,

      registrationOpen:
        isRegistrationOpen(config.thoiHan)

    });


  } catch (error) {

    return resJson({

      success: false,

      error: error.message

    });

  }

}


// ============================================================
// DO POST
// ============================================================

function doPost(e) {

  try {

    if (!e || !e.postData || !e.postData.contents) {

      return resJson({

        success: false,

        msg: "Không có dữ liệu POST."

      });

    }

    const data =
      JSON.parse(
        e.postData.contents
      );
    const ss = getSpreadsheet_();

    if (data.action === "lookupByCCCD") {
      return resJson(lookupEmployeeByCCCD_(data.cccd));
    }


    // ========================================================
    // ADMIN LOGIN
    // ========================================================

    if (data.action === "adminLogin") {

      return adminLogin(data);

    }


    // ========================================================
    // CÁC CHỨC NĂNG ADMIN
    // ========================================================
    //
    // Tất cả chức năng bắt đầu bằng checkAdmin.
    // ========================================================

    if (
      data.action === "updateThoiHan" ||
      data.action === "deleteDangKy" ||
      data.action === "deleteAllDangKy" ||
      data.action === "uploadDSCNV" ||
      data.action === "uploadBenhvien" ||
      data.action === "uploadDKCu"
    ) {

      const check =
        checkAdmin(data);

      if (!check.success) {
        return resJson(check);
      }

    }


    // ========================================================
    // UPDATE THỜI HẠN
    // ========================================================

    if (data.action === "updateThoiHan") {

      return resJson(updateThoiHan(data));

    }


    // ========================================================
    // XÓA 1 ĐĂNG KÝ
    // ========================================================

    if (data.action === "deleteDangKy") {

      return resJson(deleteDangKy(data));

    }


    // ========================================================
    // XÓA TOÀN BỘ
    // ========================================================

    if (data.action === "deleteAllDangKy") {

      return deleteAllDangKy();

    }


    // ========================================================
    // UPLOAD DSCNV
    // ========================================================

    if (data.action === "uploadDSCNV") {

      return resJson(uploadSheet(
        "DSCNV",
        data.rows
      ));

    }


    // ========================================================
    // UPLOAD BENHVIEN
    // ========================================================

    if (data.action === "uploadBenhvien") {

      return resJson(uploadSheet(
        "Benhvien",
        data.rows
      ));

    }


    // ========================================================
    // UPLOAD DKCU
    // ========================================================

    if (data.action === "uploadDKCu") {

      return resJson(uploadSheet(
        "DKCu",
        data.rows
      ));

    }


    // ========================================================
    // ĐĂNG KÝ MỚI
    // ========================================================
    //
    // PHẢI KIỂM TRA THỜI HẠN TRƯỚC KHI GHI SHEET.
    //
    // Đây là phần quan trọng nhất.
    // ========================================================

    const config =
      getConfig();

    if (
      !isRegistrationOpen(
        config.thoiHan
      )
    ) {

      return resJson({

        success: false,

        expired: true,

        registrationOpen: false,

        msg:
          "Đã hết hạn đăng ký. " +
          "Bạn vẫn có thể tra cứu thông tin nhưng " +
          "không thể đăng ký mới."

      });

    }


    // ========================================================
    // KIỂM TRA DỮ LIỆU ĐĂNG KÝ
    // ========================================================

    const hoten =
      data.hoten
        ? data.hoten.toString().trim()
        : "";

    const manv =
      data.manv
        ? data.manv.toString().trim()
        : "";

    const bophan = data.bophan ? data.bophan.toString().trim() : "";
    const cccd = digitsOnly_(data.cccd);

    if (!/^\d{12}$/.test(cccd)) return resJson({success:false,msg:"CCCD không hợp lệ (cần đúng 12 chữ số)."});
    const verified = lookupEmployeeByCCCD_(cccd);
    if (!verified.success || verified.employee.manv.toUpperCase() !== manv.toUpperCase()) return resJson({success:false,msg:"Không xác thực được nhân viên từ CCCD. Vui lòng tra cứu lại."});

    if (!hoten || !manv) {

      return resJson({

        success: false,

        msg:
          "Thiếu Họ tên hoặc Mã nhân viên."

      });

    }


    // ========================================================
    // KIỂM TRA NHÂN VIÊN ĐÃ ĐĂNG KÝ CHƯA
    // ========================================================

    const sheetDK =
      ss.getSheetByName("DangKyMoi") ||
      ss.insertSheet("DangKyMoi");

    if (sheetDK.getLastRow() === 0) {

      sheetDK.appendRow([

        "Thời gian",
        "Họ tên",
        "Mã NV",
        "Bộ phận",
        "Chức vụ",
        "KCB Cũ",
        "KCB Mới",
        "Mã BV Mới",
        "CCCD"

      ]);

    }


    const lastRow =
      sheetDK.getLastRow();

    if (lastRow >= 2) {

      const existing =
        sheetDK
          .getRange(
            2,
            3,
            lastRow - 1,
            1
          )
          .getValues();

      const manvUpper =
        manv.toUpperCase();

      for (let i = 0; i < existing.length; i++) {

        const oldManv =
          existing[i][0]
            ? existing[i][0]
                .toString()
                .trim()
                .toUpperCase()
            : "";

        if (
          oldManv &&
          oldManv === manvUpper
        ) {

          return resJson({

            success: false,

            alreadyRegistered: true,

            msg:
              "Nhân viên này đã đăng ký trước đó."

          });

        }

      }

    }


    // ========================================================
    // GHI ĐĂNG KÝ
    // ========================================================

    sheetDK.appendRow([

      new Date(),

      hoten,

      manv,

      bophan,

      data.chucvu || "",

      data.kcbcu || "",

      data.bvmoi || "",

      data.mabv || "",
      "'" + cccd

    ]);


    return resJson({

      success: true,

      msg: "Đăng ký thành công."

    });


  } catch (err) {

    return resJson({

      success: false,

      msg: err.message

    });

  }

}


// ============================================================
// ADMIN LOGIN
// ============================================================

function adminLogin(data) {

  const config =
    getConfig();

  if (
    data.u === config.adminUser &&
    data.p === config.adminPass
  ) {

    const ss =
      getSpreadsheet_();

    const sheetDK =
      ss.getSheetByName("DangKyMoi");

    const listRegistered = [];

    const thongKeBoPhan = {};

    const thongKeBenhVien = {};


    if (sheetDK) {

      const rows =
        sheetDK.getDataRange().getValues();

      for (let i = 1; i < rows.length; i++) {

        if (!rows[i][1]) {
          continue;
        }


        const boPhan =
          rows[i][3]
            ? rows[i][3]
                .toString()
                .trim()
            : "Chưa xác định";


        const benhVien =
          rows[i][6]
            ? rows[i][6]
                .toString()
                .trim()
            : "Chưa xác định";


        listRegistered.push({

          // Số dòng thật trong Google Sheet
          rowNumber: i + 1,

          tg:
            formatDateTime(rows[i][0]),

          hoten:
            rows[i][1] || "",

          manv:
            rows[i][2] || "",

          bophan:
            boPhan,

          chucvu:
            rows[i][4] || "",

          kcbcu:
            rows[i][5] || "",

          bvmoi:
            rows[i][6] || "",

          mabv:
            rows[i][7] || "",
          cccd:
            rows[i][8] || ""

        });


        thongKeBoPhan[boPhan] =
          (thongKeBoPhan[boPhan] || 0) + 1;


        thongKeBenhVien[benhVien] =
          (thongKeBenhVien[benhVien] || 0) + 1;

      }

    }


    // ========================================================
    // TỔNG NHÂN VIÊN
    // ========================================================

    let totalEmployees = 0;

    const sheetNV =
      ss.getSheetByName("DSCNV");

    if (sheetNV) {

      const nvRows =
        sheetNV.getDataRange().getValues();

      for (let i = 1; i < nvRows.length; i++) {

        if (nvRows[i][1]) {
          totalEmployees++;
        }

      }

    }


    // ========================================================
    // REPORT
    // ========================================================

    const arrBoPhan =
      Object.keys(thongKeBoPhan)
        .map(function(key) {

          return {

            name: key,

            count:
              thongKeBoPhan[key]

          };

        })
        .sort(function(a, b) {

          return b.count - a.count;

        });


    const arrBenhVien =
      Object.keys(thongKeBenhVien)
        .map(function(key) {

          return {

            name: key,

            count:
              thongKeBenhVien[key]

          };

        })
        .sort(function(a, b) {

          return b.count - a.count;

        });


    return resJson({

      success: true,

      list:
        listRegistered,

      totalEmployees:
        totalEmployees,

      reportBoPhan:
        arrBoPhan,

      reportBenhVien:
        arrBenhVien,

      thoiHan:
        config.thoiHan,

      registrationOpen:
        isRegistrationOpen(
          config.thoiHan
        )

    });

  }


  return resJson({

    success: false,

    msg:
      "Sai tài khoản hoặc mật khẩu!"

  });

}


// ============================================================
// CHECK ADMIN
// ============================================================

function checkAdmin(data) {

  const config =
    getConfig();

  if (
    data.u !== config.adminUser ||
    data.p !== config.adminPass
  ) {

    return {

      success: false,

      msg:
        "Phiên quản trị không hợp lệ."

    };

  }

  return {
    success: true
  };

}


// ============================================================
// UPDATE THỜI HẠN
// ============================================================

function updateThoiHan(data) {

  const ss =
    getSpreadsheet_();

  const sheetCfg =
    ss.getSheetByName("Config");

  if (!sheetCfg) {

    return {

      success: false,

      msg:
        "Không tìm thấy sheet Config."

    };

  }


  const newDate =
    data.newDate
      ? data.newDate.toString().trim()
      : "";

  if (!newDate) {

    return {

      success: false,

      msg:
        "Thời hạn không hợp lệ."

    };

  }


  const rows =
    sheetCfg.getDataRange().getValues();

  for (let i = 0; i < rows.length; i++) {

    if (
      rows[i][0] &&
      rows[i][0].toString().trim()
        === "ThoiHan"
    ) {

      const deadlineCell = sheetCfg.getRange(i + 1, 2);
      // Lưu dạng chuỗi cố định để Sheets không tự đổi múi giờ/định dạng ngày.
      deadlineCell.setNumberFormat("@");
      deadlineCell.setValue(newDate);

      return {

        success: true,

        msg:
          "Đã cập nhật thời hạn."

      };

    }

  }


  // Nếu Config chưa có ThoiHan
  const newRow = sheetCfg.getLastRow() + 1;
  sheetCfg.getRange(newRow, 1).setValue("ThoiHan");
  sheetCfg.getRange(newRow, 2).setNumberFormat("@");
  sheetCfg.getRange(newRow, 2).setValue(newDate);

  return {

    success: true,

    msg:
      "Đã thêm thời hạn vào Config."

  };

}


// ============================================================
// XÓA 1 ĐĂNG KÝ
// ============================================================

function deleteDangKy(data) {

  const ss =
    getSpreadsheet_();

  const sheet =
    ss.getSheetByName("DangKyMoi");

  if (!sheet) {

    return {

      success: false,

      msg:
        "Không tìm thấy sheet DangKyMoi."

    };

  }


  const rowNumber =
    Number(data.rowNumber);

  if (
    !Number.isInteger(rowNumber) ||
    rowNumber < 2 ||
    rowNumber > sheet.getLastRow()
  ) {

    return {

      success: false,

      msg:
        "Số dòng không hợp lệ."

    };

  }


  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    return { success: false, msg: "Hệ thống đang xử lý dữ liệu khác. Vui lòng thử lại." };
  }

  try {
    // Không xóa dòng trống hoặc dòng tiêu đề do dữ liệu đã thay đổi.
    const rowValues = sheet.getRange(rowNumber, 1, 1, sheet.getLastColumn()).getValues()[0];
    if (!rowValues.some(function(value) { return value !== "" && value !== null; })) {
      return { success: false, msg: "Bản ghi không còn tồn tại. Vui lòng tải lại danh sách." };
    }
    sheet.deleteRow(rowNumber);
  } finally {
    lock.releaseLock();
  }


  return {

    success: true,

    msg:
      "Đã xóa đăng ký."

  };

}


// ============================================================
// XÓA TOÀN BỘ ĐĂNG KÝ
// ============================================================

function deleteAllDangKy() {

  const ss =
    getSpreadsheet_();

  const sheet =
    ss.getSheetByName("DangKyMoi");

  if (!sheet) {

    return {

      success: true,

      msg:
        "Không có dữ liệu đăng ký."

    };

  }


  const lastRow =
    sheet.getLastRow();


  if (lastRow > 1) {

    sheet
      .getRange(
        2,
        1,
        lastRow - 1,
        sheet.getLastColumn()
      )
      .clearContent();

  }


  return {

    success: true,

    msg:
      "Đã xóa toàn bộ danh sách đăng ký."

  };

}


// ============================================================
// UPLOAD / THAY TOÀN BỘ SHEET
// ============================================================

function validateCatalogRows_(sheetName, rows) {
  if (!Array.isArray(rows) || rows.length < 4) return {success:false,msg:"File phải có 3 dòng đầu theo mẫu và ít nhất 1 dòng dữ liệu từ dòng 4."};
  const isBV = sheetName === "Benhvien", requiredCols = isBV ? 7 : 4;
  const header = (rows[2] || []).map(v => String(v == null ? "" : v).trim().toLowerCase());
  const expected = isBV ? ["stt","tên bệnh viện","mã bệnh viện","cấp chuyên môn","loại hình bv","địa chỉ","thời gian kcb"] : ["stt","họ và tên","số bảo hiểm","nơi đăng ký kcb cũ"];
  for (let i=0;i<expected.length;i++) if ((header[i]||"") !== expected[i]) return {success:false,msg:"Sai cấu trúc mẫu tại cột "+String.fromCharCode(65+i)+". Mong đợi: '"+expected[i]+"'. Hãy tải file mẫu từ Dashboard."};
  let valid=0, blank=0; const errors=[];
  for (let i=3;i<rows.length;i++) {
    const row=Array.isArray(rows[i])?rows[i]:[]; const v=row.slice(0,requiredCols).map(x=>String(x==null?"":x).trim());
    if(v.every(x=>!x)){blank++;continue;}
    const missing=isBV?(!v[1]?"Thiếu tên bệnh viện":(!v[2]?"Thiếu mã bệnh viện":"")):(!v[1]?"Thiếu họ tên":(!v[2]?"Thiếu số bảo hiểm":(!v[3]?"Thiếu nơi KCB cũ":"")));
    if(missing) errors.push("Dòng "+(i+1)+": "+missing); else valid++;
  }
  if(!valid) return {success:false,msg:"Không có dòng dữ liệu hợp lệ từ dòng 4 trở đi."};
  if(errors.length) return {success:false,msg:"Có "+errors.length+" dòng lỗi. Không ghi dữ liệu để tránh mất danh sách cũ. "+errors.slice(0,10).join("; ")+(errors.length>10?"; ...":"")};
  return {success:true,validRows:valid,blankRows:blank};
}

function uploadSheet(sheetName, rows) {
  const ss=getSpreadsheet_();
  if(!Array.isArray(rows)||!rows.length) return {success:false,msg:"File Excel không có dữ liệu."};
  if(rows.length>20003) return {success:false,msg:"File quá lớn. Tối đa 20.000 dòng dữ liệu."};
  const isCatalog=sheetName==="Benhvien"||sheetName==="DKCu";
  const validation=isCatalog?validateCatalogRows_(sheetName,rows):null;
  if(validation&&!validation.success) return validation;
  const lock=LockService.getScriptLock(); lock.waitLock(30000);
  try {
    let sheet=ss.getSheetByName(sheetName); if(!sheet) sheet=ss.insertSheet(sheetName);
    let backupName="";
    if(isCatalog&&sheet.getLastRow()>0){
      const stamp=Utilities.formatDate(new Date(),TZ,"yyyyMMdd_HHmmss"); backupName=(sheetName+"_Backup_"+stamp).substring(0,99); let n=1;
      while(ss.getSheetByName(backupName)) backupName=(sheetName+"_Backup_"+stamp+"_"+n++).substring(0,99);
      sheet.copyTo(ss).setName(backupName);
    }
    const numCols=rows.reduce((m,r)=>Math.max(m,Array.isArray(r)?r.length:0),0);
    if(!numCols) return {success:false,msg:"Không tìm thấy cột dữ liệu."};
    const normalized=rows.map(r=>{const a=new Array(numCols).fill("");if(Array.isArray(r))for(let i=0;i<Math.min(r.length,numCols);i++)a[i]=r[i]==null?"":r[i];return a;});
    sheet.clearContents();
    if(sheet.getMaxColumns()<numCols) sheet.insertColumnsAfter(sheet.getMaxColumns(),numCols-sheet.getMaxColumns());
    if(sheet.getMaxRows()<normalized.length) sheet.insertRowsAfter(sheet.getMaxRows(),normalized.length-sheet.getMaxRows());
    sheet.getRange(1,1,normalized.length,numCols).setValues(normalized); SpreadsheetApp.flush();
    return {success:true,msg:"Đã thay thế toàn bộ dữ liệu sheet "+sheetName+" ("+(validation?validation.validRows:rows.length)+" dòng dữ liệu)."+(backupName?" Đã sao lưu dữ liệu cũ tại sheet "+backupName+".":""),backupSheet:backupName};
  } finally {lock.releaseLock();}
}


// ============================================================
// ============================================================
// JSON RESPONSE
// ============================================================

function resJson(obj) {

  return ContentService

    .createTextOutput(
      JSON.stringify(obj)
    )

    .setMimeType(
      ContentService.MimeType.JSON
    );

}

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


// ============================================================
// GET CONFIG
// ============================================================

function getConfig() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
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

    const ss = SpreadsheetApp.getActiveSpreadsheet();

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

      dscnv: dscnv,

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

  const ss =
    SpreadsheetApp.getActiveSpreadsheet();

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

      return updateThoiHan(data);

    }


    // ========================================================
    // XÓA 1 ĐĂNG KÝ
    // ========================================================

    if (data.action === "deleteDangKy") {

      return deleteDangKy(data);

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

      return uploadSheet(
        "DSCNV",
        data.rows
      );

    }


    // ========================================================
    // UPLOAD BENHVIEN
    // ========================================================

    if (data.action === "uploadBenhvien") {

      return uploadSheet(
        "Benhvien",
        data.rows
      );

    }


    // ========================================================
    // UPLOAD DKCU
    // ========================================================

    if (data.action === "uploadDKCu") {

      return uploadSheet(
        "DKCu",
        data.rows
      );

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

    const bophan =
      data.bophan
        ? data.bophan.toString().trim()
        : "";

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
        "Mã BV Mới"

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

      data.mabv || ""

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
      SpreadsheetApp.getActiveSpreadsheet();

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
            rows[i][7] || ""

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
    SpreadsheetApp.getActiveSpreadsheet();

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

      sheetCfg
        .getRange(i + 1, 2)
        .setValue(newDate);

      return {

        success: true,

        msg:
          "Đã cập nhật thời hạn."

      };

    }

  }


  // Nếu Config chưa có ThoiHan
  sheetCfg.appendRow([
    "ThoiHan",
    newDate
  ]);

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
    SpreadsheetApp.getActiveSpreadsheet();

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
    !rowNumber ||
    rowNumber < 2 ||
    rowNumber > sheet.getLastRow()
  ) {

    return {

      success: false,

      msg:
        "Số dòng không hợp lệ."

    };

  }


  sheet.deleteRow(rowNumber);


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
    SpreadsheetApp.getActiveSpreadsheet();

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

function uploadSheet(sheetName, rows) {

  const ss =
    SpreadsheetApp.getActiveSpreadsheet();

  if (
    !rows ||
    !Array.isArray(rows) ||
    rows.length === 0
  ) {

    return {

      success: false,

      msg:
        "File Excel không có dữ liệu."

    };

  }


  // Giới hạn an toàn
  if (rows.length > 20000) {

    return {

      success: false,

      msg:
        "File quá lớn. Tối đa 20.000 dòng."

    };

  }


  let sheet =
    ss.getSheetByName(sheetName);


  if (!sheet) {

    sheet =
      ss.insertSheet(sheetName);

  }


  // Xóa toàn bộ nội dung cũ
  sheet.clearContents();


  const numRows =
    rows.length;


  let numCols = 0;

  rows.forEach(function(row) {

    if (
      Array.isArray(row) &&
      row.length > numCols
    ) {

      numCols = row.length;

    }

  });


  if (numCols === 0) {

    return {

      success: false,

      msg:
        "Không tìm thấy cột dữ liệu."

    };

  }


  // Đảm bảo đủ cột
  if (sheet.getMaxColumns() < numCols) {

    sheet.insertColumnsAfter(
      sheet.getMaxColumns(),
      numCols -
      sheet.getMaxColumns()
    );

  }


  // Chuẩn hóa số cột
  const normalizedRows =
    rows.map(function(row) {

      const result =
        new Array(numCols)
          .fill("");

      for (
        let i = 0;
        i < row.length && i < numCols;
        i++
      ) {

        result[i] =
          row[i];

      }

      return result;

    });


  sheet
    .getRange(
      1,
      1,
      numRows,
      numCols
    )
    .setValues(
      normalizedRows
    );


  return {

    success: true,

    msg:
      "Đã cập nhật sheet " +
      sheetName +
      " (" +
      numRows +
      " dòng)."

  };

}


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

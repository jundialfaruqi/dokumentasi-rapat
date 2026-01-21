/**
 * Fungsi untuk menampilkan halaman web dengan navigasi parameter
 */
function doGet(e) {
  const page = e.parameter.page || "Login";
  const id = e.parameter.id || null;

  // Logika redirect sisi server untuk Index jika tidak ada parameter page (opsional)
  // Tapi karena sistem kita menggunakan parameter ?page=, kita tangani di template

  try {
    // Jika user mengakses halaman selain Login tapi belum auth (di sisi client),
    // sistem akan tetap memuat template Index namun Index.html punya proteksi localStorage.
    const template = HtmlService.createTemplateFromFile(page);
    template.editId = id; // Kirim ID ke template
    return template
      .evaluate()
      .setTitle("Sistem Pendataan Dokumentasi Rapat")
      .addMetaTag("viewport", "width=device-width, initial-scale=1")
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  } catch (error) {
    return HtmlService.createHtmlOutput(
      "Error: Halaman tidak ditemukan atau terjadi kesalahan server. " +
        error.message,
    );
  }
}

/**
 * Fungsi untuk mendapatkan URL aplikasi saat ini (untuk redirect)
 */
function getScriptUrl() {
  var url = ScriptApp.getService().getUrl();
  // Pastikan URL tidak berakhir dengan parameter atau slash berlebih
  if (url.indexOf("?") !== -1) {
    url = url.split("?")[0];
  }
  return url;
}

/**
 * Fungsi untuk mengambil semua data dari Google Sheets
 */
function getData() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName("DataRapat");

    if (!sheet) {
      return [];
    }

    const data = sheet.getDataRange().getValues();
    if (data.length <= 1) return [];

    const rows = data.slice(1);

    return rows
      .map((row, index) => ({
        id: index + 2, // Baris di Spreadsheet (baris 1 header, baris 2 data pertama)
        tanggal:
          row[0] instanceof Date ? row[0].toISOString() : row[0].toString(),
        hari: row[1] ? row[1].toString() : "",
        pakaian: row[2] ? row[2].toString() : "",
        keterangan: row[3] ? row[3].toString() : "",
        foto: row[4] ? row[4].toString() : "",
      }))
      .reverse();
  } catch (error) {
    return [];
  }
}

/**
 * Fungsi untuk menyimpan data ke Google Sheets
 */
function saveData(formData) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName("DataRapat");

    if (!sheet) {
      sheet = ss.insertSheet("DataRapat");
      sheet.appendRow(["Tanggal", "Hari", "Pakaian", "Keterangan", "Foto"]);
      sheet.getRange(1, 1, 1, 5).setFontWeight("bold").setBackground("#f3f3f3");
    }

    const tanggalObj = new Date(formData.tanggal);

    sheet.appendRow([
      tanggalObj,
      formData.hari,
      formData.pakaian,
      formData.keterangan,
      formData.foto,
    ]);

    SpreadsheetApp.flush();

    return { success: true, message: "Data berhasil disimpan!" };
  } catch (error) {
    return { success: false, message: "Error: " + error.toString() };
  }
}

/**
 * Fungsi untuk menghapus data berdasarkan nomor baris
 */
function deleteData(id) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("DataRapat");
    if (!sheet) return { success: false, message: "Sheet tidak ditemukan" };

    sheet.deleteRow(id);
    SpreadsheetApp.flush();
    return { success: true, message: "Data berhasil dihapus" };
  } catch (error) {
    return { success: false, message: error.toString() };
  }
}

/**
 * Fungsi untuk mengambil satu data berdasarkan ID (baris) untuk diedit
 */
function getDataById(id) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("DataRapat");
    const rowData = sheet.getRange(id, 1, 1, 5).getValues()[0];

    let tanggalVal = rowData[0];
    if (tanggalVal instanceof Date) {
      // Format ke YYYY-MM-DD untuk input type="date"
      tanggalVal = tanggalVal.toISOString().split("T")[0];
    }

    return {
      id: id,
      tanggal: tanggalVal,
      hari: rowData[1],
      pakaian: rowData[2],
      keterangan: rowData[3],
      foto: rowData[4],
    };
  } catch (error) {
    return null;
  }
}

/**
 * Fungsi untuk memperbarui data yang sudah ada
 */
function updateData(id, formData) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName("DataRapat");
    const tanggalObj = new Date(formData.tanggal);

    sheet
      .getRange(id, 1, 1, 5)
      .setValues([
        [
          tanggalObj,
          formData.hari,
          formData.pakaian,
          formData.keterangan,
          formData.foto,
        ],
      ]);

    SpreadsheetApp.flush();
    return { success: true, message: "Data berhasil diperbarui" };
  } catch (error) {
    return { success: false, message: error.toString() };
  }
}

/**
 * Fungsi untuk memverifikasi login
 */
function verifyLogin(username, password) {
  // Username: spbe, Password: spbe2026
  if (username === "spbe" && password === "spbe") {
    return { success: true };
  }
  return { success: false };
}

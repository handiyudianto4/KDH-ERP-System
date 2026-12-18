// ==========================================
// CORE APP ENGINE
// ==========================================
function doGet() {
  return HtmlService.createTemplateFromFile("Index")
    .evaluate()
    .setTitle("Sistem ERP - KDH")
    .addMetaTag("viewport", "width=device-width, initial-scale=1");
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// ==========================================
// BACKEND HELPERS (DRY & REUSABLE)
// ==========================================
function _getOrCreateSheet(sheetName, defaultHeaders) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    if (defaultHeaders && defaultHeaders.length > 0) {
      sheet.appendRow(defaultHeaders);
      sheet.getRange(1, 1, 1, defaultHeaders.length).setFontWeight("bold").setBackground("#f3f3f3");
    }
  }
  return sheet;
}

function _parseAngkaBackend(val) {
  if (typeof val === "number") return val;
  if (!val) return 0;
  var str = val.toString().trim();
  if (str.indexOf(",") !== -1) {
    return parseFloat(str.replace(/\./g, "").replace(/,/g, "."));
  }
  return parseFloat(str) || 0;
}

function parseAngkaBackend(val) {
  return _parseAngkaBackend(val);
}

// ==========================================
// 1. FUNGSI LOGIN
// ==========================================
function verifyLogin(inputUsername, password) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) return { success: false, errorMsg: "Spreadsheet tidak terhubung." };

    var sheet = ss.getSheetByName("Users");
    var hardcodedUsers = {
      admin: { nama: "Handi", pass: "testing1", role: "admin" }
    };

    if (sheet) {
      var lastRow = sheet.getLastRow();
      if (lastRow > 0) {
        var data = sheet.getDataRange().getDisplayValues();
        for (var i = 1; i < data.length; i++) {
          if (data[i][1] === inputUsername && data[i][2] === password) {
            var role = data[i][3] ? data[i][3].toString().toLowerCase() : "user";
            return { success: true, role: role, nama: data[i][0] };
          }
        }
      }
    }

    if (hardcodedUsers[inputUsername] && hardcodedUsers[inputUsername].pass === password) {
      return {
        success: true,
        role: hardcodedUsers[inputUsername].role,
        nama: hardcodedUsers[inputUsername].nama
      };
    }

    return { success: false, role: "", nama: "" };
  } catch (error) {
    return { success: false, role: "", nama: "", errorMsg: error.toString() };
  }
}

// ==========================================
// 2. FUNGSI HISTORY (AUTO-PURGE > 3 BULAN SEBELUMNYA)
// ==========================================
function getHistoryData() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("History");
  if (!sheet) return [];
  var lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];

  var data = sheet.getDataRange().getDisplayValues();
  var headers = data.shift();

  // Hitung batas awal 3 bulan sebelum bulan berjalan (Contoh Nov 2026 -> 1 Agustus 2026)
  var now = new Date();
  var cutoffDate = new Date(now.getFullYear(), now.getMonth() - 3, 1);
  var cutoffYm = Utilities.formatDate(cutoffDate, Session.getScriptTimeZone(), "yyyy-MM");

  var validData = [];
  var hasOldData = false;

  for (var i = 0; i < data.length; i++) {
    var tglStr = (data[i][2] || "").toString().trim();
    var ym = tglStr.substring(0, 7); // Format: YYYY-MM

    // Jika format tanggal valid dan lebih tua dari batas 3 bulan sebelumnya, tandai untuk dihapus
    if (ym && /^\d{4}-\d{2}$/.test(ym) && ym < cutoffYm) {
      hasOldData = true;
    } else {
      validData.push(data[i]);
    }
  }

  // Force Delete baris lama langsung dari Sheet agar database tidak berat
  if (hasOldData) {
    sheet.getRange(2, 1, lastRow - 1, headers.length).clearContent();
    if (validData.length > 0) {
      sheet.getRange(2, 1, validData.length, headers.length).setValues(validData);
    }
    SpreadsheetApp.flush();
  }

  return validData;
}


function catatHistory(actor, role, tindakan) {
  actor = actor || "Sistem";
  role = role || "-";
  var sheet = _getOrCreateSheet("History", ["Nama", "Role", "Tanggal", "Perubahan"]);
  var date = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");
  sheet.appendRow([actor, role, date, tindakan]);
}

// ==========================================
// 3. FUNGSI BARANG
// ==========================================
function getBarangData() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Barang");
  if (!sheet) return [];
  var data = sheet.getDataRange().getValues();
  data.shift();
  return data;
}

function tambahBarang(nama, warna, hpp, hargaJual, actor, role) {
  var sheet = _getOrCreateSheet("Barang", ["Nama Barang", "Warna", "HPP", "Harga Jual"]);
  sheet.appendRow([nama, warna, hpp, hargaJual]);
  catatHistory(actor, role, `Menambahkan Barang: ${nama} | Detail: (Warna: ${warna}, HPP: ${hpp}, Jual: ${hargaJual})`);
  return true;
}

function editBarang(rowIndex, nama, warna, hpp, hargaJual, actor, role) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Barang");
  if (!sheet) return false;

  var rowNumber = rowIndex + 2;
  var oldNama = sheet.getRange(rowNumber, 1).getValue();
  var oldWarna = sheet.getRange(rowNumber, 2).getValue();
  var oldHpp = sheet.getRange(rowNumber, 3).getValue();
  var oldHarga = sheet.getRange(rowNumber, 4).getValue();

  var ubah = [];
  if (oldNama != nama) ubah.push(`Nama: ${oldNama} -> ${nama}`);
  if (oldWarna != warna) ubah.push(`Warna: ${oldWarna} -> ${warna}`);
  if (oldHpp != hpp) ubah.push(`HPP: ${oldHpp} -> ${hpp}`);
  if (oldHarga != hargaJual) ubah.push(`Harga: ${oldHarga} -> ${hargaJual}`);

  var detail = `Mengedit Barang '${oldNama}'` + (ubah.length > 0 ? ` | Perubahan: [${ubah.join(", ")}]` : ` | (Tidak ada nilai yang diubah)`);

  sheet.getRange(rowNumber, 1, 1, 4).setValues([[nama, warna, hpp, hargaJual]]);
  catatHistory(actor, role, detail);

  if (oldNama != nama) {
    var sheetStok = ss.getSheetByName("Stok");
    if (sheetStok) {
      var dataStok = sheetStok.getDataRange().getValues();
      var updateCount = 0;
      for (var i = 1; i < dataStok.length; i++) {
        if (dataStok[i][0] == oldNama) {
          sheetStok.getRange(i + 1, 1).setValue(nama);
          updateCount++;
        }
      }
      if (updateCount > 0) {
        catatHistory("Sistem", "-", `Auto-Update Stok: ${updateCount} baris stok diubah namanya dari '${oldNama}' menjadi '${nama}' mengikuti Master Barang.`);
      }
    }
  }
  return true;
}

function hapusBarang(rowIndex, actor, role) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Barang");
  if (!sheet) return false;
  var rowNumber = rowIndex + 2;
  var namaItem = sheet.getRange(rowNumber, 1).getValue();
  sheet.deleteRow(rowNumber);
  catatHistory(actor, role, `Menghapus Barang: ${namaItem}`);
  return true;
}

// ==========================================
// 4. FUNGSI PELANGGAN
// ==========================================
function getPelangganData() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Pelanggan");
  if (!sheet) return [];
  var data = sheet.getDataRange().getValues();
  data.shift();
  return data;
}

function tambahPelanggan(nama, nohp, alamat, jumlah, status, actor, role) {
  var sheet = _getOrCreateSheet("Pelanggan", ["Nama Pelanggan", "No HP", "Alamat", "Jumlah Pembelian", "Status"]);
  sheet.appendRow([nama, nohp, alamat, jumlah, status]);
  catatHistory(actor, role, `Menambahkan Pelanggan: ${nama} | Status: ${status}`);
  return true;
}

function editPelanggan(rowIndex, nama, nohp, alamat, jumlah, status, actor, role) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Pelanggan");
  if (!sheet) return false;
  var rowNumber = rowIndex + 2;
  var oldVals = sheet.getRange(rowNumber, 1, 1, 5).getValues()[0];

  var ubah = [];
  if (oldVals[0] != nama) ubah.push(`Nama: ${oldVals[0]} -> ${nama}`);
  if (oldVals[1] != nohp) ubah.push(`No HP: ${oldVals[1]} -> ${nohp}`);
  if (oldVals[2] != alamat) ubah.push(`Alamat: ${oldVals[2]} -> ${alamat}`);
  if (oldVals[3] != jumlah) ubah.push(`Jumlah: ${oldVals[3]} -> ${jumlah}`);
  if (oldVals[4] != status) ubah.push(`Status: ${oldVals[4]} -> ${status}`);

  var detail = `Mengedit Pelanggan '${oldVals[0]}'` + (ubah.length > 0 ? ` | Perubahan: [${ubah.join(", ")}]` : "");
  sheet.getRange(rowNumber, 1, 1, 5).setValues([[nama, nohp, alamat, jumlah, status]]);
  catatHistory(actor, role, detail);
  return true;
}

function hapusPelanggan(rowIndex, actor, role) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Pelanggan");
  if (!sheet) return false;
  var rowNumber = rowIndex + 2;
  var namaItem = sheet.getRange(rowNumber, 1).getValue();
  sheet.deleteRow(rowNumber);
  catatHistory(actor, role, `Menghapus Pelanggan: ${namaItem}`);
  return true;
}

// ==========================================
// 5. FUNGSI USER
// ==========================================
function getUsersData() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Users");
  if (!sheet) return [];
  var data = sheet.getDataRange().getValues();
  data.shift();
  return data;
}

function tambahUserAdmin(nama, username, password, targetRole, actor, role) {
  var sheet = _getOrCreateSheet("Users", ["Nama", "Username", "Password", "Role"]);
  var data = sheet.getDataRange().getValues();

  for (var i = 1; i < data.length; i++) {
    if (data[i][1] && data[i][1].toString().toLowerCase() === username.toLowerCase()) {
      return { success: false, message: "Username sudah digunakan, silakan pilih yang lain!" };
    }
  }

  sheet.appendRow([nama, username, password, targetRole]);
  catatHistory(actor, role, `Membuat Akun: ${nama} | Username: ${username} | Role: ${targetRole}`);
  return { success: true };
}

function editUser(rowIndex, nama, username, password, targetRole, actor, role) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Users");
  if (!sheet) return { success: false };
  var rowNumber = rowIndex + 2;

  var oldVals = sheet.getRange(rowNumber, 1, 1, 4).getValues()[0];
  var ubah = [];
  if (oldVals[0] != nama) ubah.push(`Nama: ${oldVals[0]} -> ${nama}`);
  if (oldVals[1] != username) ubah.push(`Username: ${oldVals[1]} -> ${username}`);
  if (password) ubah.push(`Sandi: (Diperbarui)`);
  if (oldVals[3] != targetRole) ubah.push(`Role: ${oldVals[3]} -> ${targetRole}`);

  var detail = `Mengedit Akun '${oldVals[1]}'` + (ubah.length > 0 ? ` | Perubahan: [${ubah.join(", ")}]` : "");
  sheet.getRange(rowNumber, 1, 1, 4).setValues([[nama, username, password || oldVals[2], targetRole]]);
  catatHistory(actor, role, detail);
  return { success: true };
}

function hapusUser(rowIndex, actor, role) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Users");
  if (!sheet) return false;
  var rowNumber = rowIndex + 2;
  var usernameItem = sheet.getRange(rowNumber, 2).getValue();
  sheet.deleteRow(rowNumber);
  catatHistory(actor, role, `Menghapus Akun dengan Username: ${usernameItem}`);
  return true;
}

// ==========================================
// 6. FUNGSI STOK
// ==========================================
function getStokData() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetStok = ss.getSheetByName("Stok");
  var sheetBarang = ss.getSheetByName("Barang");
  if (!sheetStok) return [];

  var dataStok = sheetStok.getDataRange().getValues();
  dataStok.shift();

  var dataBarang = sheetBarang ? sheetBarang.getDataRange().getValues() : [];
  var hppMap = {};
  for (var j = 1; j < dataBarang.length; j++) {
    hppMap[dataBarang[j][0]] = _parseAngkaBackend(dataBarang[j][2]);
  }

  for (var i = 0; i < dataStok.length; i++) {
    var nama = dataStok[i][0];
    var yard = _parseAngkaBackend(dataStok[i][3]);
    var hpp = hppMap[nama] || 0;
    dataStok[i][4] = hpp * yard;
  }
  return dataStok;
}

function _withStokLock(fn) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    throw new Error("Sistem sedang memproses transaksi lain. Silakan coba beberapa saat lagi.");
  }
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

function _normKeyStok(nama, warna) {
  return String(nama || "").trim().toLowerCase() + "||" + String(warna || "").trim().toLowerCase();
}

function _roundYard(val) {
  return Math.round((parseFloat(val) || 0) * 100) / 100;
}

function _parseRincianArr(raw) {
  var arr = [];
  if (Array.isArray(raw)) {
    arr = raw;
  } else if (typeof raw === "string" && raw.trim() !== "") {
    try {
      var parsed = JSON.parse(raw);
      if (Array.isArray(parsed)) arr = parsed;
    } catch (e) {}
  }
  var result = [];
  for (var i = 0; i < arr.length; i++) {
    var v = arr[i];
    if (v === "" || v === null || v === undefined) continue;
    var num = _roundYard(_parseAngkaBackend(v));
    if (!isNaN(num) && num > 0) result.push(num);
  }
  return result;
}

function _sumRolls(rolls) {
  var total = 0;
  for (var i = 0; i < rolls.length; i++) {
    total += rolls[i];
  }
  return _roundYard(total);
}

function _extractDetailsMap(detailsArr) {
  var map = {};
  var list = Array.isArray(detailsArr) ? detailsArr : [];
  for (var i = 0; i < list.length; i++) {
    var item = list[i];
    if (!item) continue;
    var nama = String(item.nama || "").trim();
    var warna = String(item.warna || "").trim();
    if (!nama) continue;

    var key = _normKeyStok(nama, warna);
    if (!map[key]) {
      map[key] = {
        nama: nama,
        warna: warna,
        rolls: [],
        legacyPcs: 0,
        legacyYard: 0
      };
    }

    var rolls = _parseRincianArr(item.rincianYard);
    if (rolls.length > 0) {
      map[key].rolls = map[key].rolls.concat(rolls);
    } else {
      var p = parseInt(item.pcs, 10) || 0;
      var y = _roundYard(_parseAngkaBackend(item.yard));
      map[key].legacyPcs += p;
      map[key].legacyYard = _roundYard(map[key].legacyYard + y);
    }
  }
  return map;
}

function _hitungSelisihDetails(oldDetails, newDetails) {
  var oldMap = _extractDetailsMap(oldDetails);
  var newMap = _extractDetailsMap(newDetails);
  var allKeys = {};
  Object.keys(oldMap).forEach(function (k) { allKeys[k] = true; });
  Object.keys(newMap).forEach(function (k) { allKeys[k] = true; });

  var diffs = [];
  Object.keys(allKeys).forEach(function (key) {
    var o = oldMap[key] || { nama: "", warna: "", rolls: [], legacyPcs: 0, legacyYard: 0 };
    var n = newMap[key] || { nama: "", warna: "", rolls: [], legacyPcs: 0, legacyYard: 0 };

    var oldRolls = o.rolls.slice();
    var newRolls = n.rolls.slice();

    for (var i = oldRolls.length - 1; i >= 0; i--) {
      var idx = newRolls.indexOf(oldRolls[i]);
      if (idx !== -1) {
        oldRolls.splice(i, 1);
        newRolls.splice(idx, 1);
      }
    }

    diffs.push({
      key: key,
      nama: n.nama || o.nama,
      warna: n.warna || o.warna,
      removedFromNota: oldRolls,
      addedToNota: newRolls,
      legacyPcsDelta: n.legacyPcs - o.legacyPcs,
      legacyYardDelta: _roundYard(n.legacyYard - o.legacyYard)
    });
  });

  return diffs;
}

function _buildStokRollPool() {
  var sheetStok = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Stok");
  var pool = {};
  if (!sheetStok) return pool;

  var dataStok = sheetStok.getDataRange().getValues();
  for (var j = 1; j < dataStok.length; j++) {
    var key = _normKeyStok(dataStok[j][0], dataStok[j][1]);
    var rolls = _parseRincianArr(dataStok[j][5]);
    if (!pool[key]) pool[key] = [];
    pool[key] = pool[key].concat(rolls);
  }
  return pool;
}

function _validasiRollsDiPool(requests, errorFormatter) {
  var pool = _buildStokRollPool();
  for (var i = 0; i < requests.length; i++) {
    var req = requests[i];
    var rollsNeeded = req.rolls || [];
    if (rollsNeeded.length === 0) continue;

    var key = _normKeyStok(req.nama, req.warna);
    if (!pool[key]) pool[key] = [];

    var missingRolls = [];
    for (var k = 0; k < rollsNeeded.length; k++) {
      var idx = pool[key].indexOf(rollsNeeded[k]);
      if (idx === -1) {
        missingRolls.push(rollsNeeded[k]);
      } else {
        pool[key].splice(idx, 1);
      }
    }

    if (missingRolls.length > 0) {
      return {
        isValid: false,
        message: errorFormatter(missingRolls, req.nama, req.warna)
      };
    }
  }
  return { isValid: true };
}

function tambahDataStok(nama, warna, pcs, yard, rincianJSON, actor, role) {
  return _withStokLock(function () {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = _getOrCreateSheet("Stok", ["Nama", "Warna", "Pcs", "Yard", "Saldo", "Rincian"]);
    var data = sheet.getDataRange().getValues();
    var namaClean = String(nama || "").trim();
    var warnaClean = String(warna || "").trim();
    var targetKey = _normKeyStok(namaClean, warnaClean);
    var newRincian = _parseRincianArr(rincianJSON);
    var pcsNum = parseInt(pcs, 10) || 0;
    var yardNum = _roundYard(yard);

    for (var i = 1; i < data.length; i++) {
      if (_normKeyStok(data[i][0], data[i][1]) === targetKey) {
        var oldPcs = _parseAngkaBackend(data[i][2]);
        var oldYard = _parseAngkaBackend(data[i][3]);
        var oldRincian = _parseRincianArr(data[i][5]);
        var combinedRincian = oldRincian.concat(newRincian);

        var finalPcs = oldPcs + pcsNum;
        var finalYard = _roundYard(oldYard + yardNum);
        if (oldPcs === oldRincian.length && newRincian.length === pcsNum) {
          finalPcs = combinedRincian.length;
          finalYard = _sumRolls(combinedRincian);
        }

        sheet.getRange(i + 1, 3).setValue(finalPcs);
        sheet.getRange(i + 1, 4).setValue(finalYard);
        sheet.getRange(i + 1, 6).setValue(JSON.stringify(combinedRincian));
        catatHistory(actor, role, `Menambah Stok Manual: ${namaClean} (${warnaClean}) | Pcs: +${pcsNum}`);
        SpreadsheetApp.flush();
        return true;
      }
    }

    sheet.appendRow([namaClean, warnaClean, pcsNum, yardNum, "", JSON.stringify(newRincian)]);
    catatHistory(actor, role, `Input Stok Baru: ${namaClean} (${warnaClean})`);
    SpreadsheetApp.flush();
    return true;
  });
}

function editDataStok(rowIndex, nama, warna, pcs, yard, rincianJSON, actor, role) {
  if (String(role).toLowerCase() !== "admin") return false;
  return _withStokLock(function () {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Stok");
    if (!sheet) return false;
    var row = rowIndex + 2;
    if (row < 2 || row > sheet.getLastRow()) return false;

    var namaClean = String(nama || "").trim();
    var warnaClean = String(warna || "").trim();
    var pcsNum = parseInt(pcs, 10) || 0;
    var yardNum = _roundYard(yard);
    var newArr = _parseRincianArr(rincianJSON);
    newArr.sort(function (a, b) { return a - b; });
    var cleanRincianJSON = JSON.stringify(newArr);

    var oldPcs = sheet.getRange(row, 3).getValue();
    var oldArr = _parseRincianArr(sheet.getRange(row, 6).getValue());

    sheet.getRange(row, 1, 1, 6).setValues([[namaClean, warnaClean, pcsNum, yardNum, sheet.getRange(row, 5).getValue(), cleanRincianJSON]]);

    var detail = `Mengedit Stok Manual: ${namaClean} (${warnaClean})`;
    var ubah = [];
    if (oldPcs != pcsNum) ubah.push(`Pcs: ${oldPcs} -> ${pcsNum}`);

    var oldTemp = oldArr.slice();
    var newTemp = newArr.slice();
    for (var i = oldTemp.length - 1; i >= 0; i--) {
      var idxInNew = newTemp.indexOf(oldTemp[i]);
      if (idxInNew !== -1) {
        oldTemp.splice(i, 1);
        newTemp.splice(idxInNew, 1);
      }
    }

    if (oldTemp.length > 0 && newTemp.length > 0) {
      ubah.push(`Rincian diubah: [${oldTemp.join(", ")}] -> [${newTemp.join(", ")}]`);
    } else if (oldTemp.length > 0) {
      ubah.push(`Rincian dihapus: [${oldTemp.join(", ")}]`);
    } else if (newTemp.length > 0) {
      ubah.push(`Rincian ditambah: [${newTemp.join(", ")}]`);
    }

    detail += ubah.length > 0 ? ` | Perubahan: ${ubah.join(" | ")}` : ` | (Tidak ada rincian yang berubah)`;
    catatHistory(actor, role, detail);
    SpreadsheetApp.flush();
    return true;
  });
}

function hapusDataStok(rowIndex, actor, role) {
  if (String(role).toLowerCase() !== "admin") return false;
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Stok");
  var row = rowIndex + 2;
  var nama = sheet.getRange(row, 1).getValue();
  sheet.deleteRow(row);
  catatHistory(actor, role, `Menghapus Stok: ${nama}`);
  SpreadsheetApp.flush();
  return true;
}

function deleteDataStokGudang(rowIndex, actor, role) {
  return hapusDataStok(rowIndex, actor, role);
}

// ==========================================
// 7. FUNGSI MUTASI NOTA & STOK
// ==========================================
function _updateStokDariNota(nama, warna, pcsChange, yardChange, rincianArr, actionType) {
  var sheetStok = actionType === "in"
    ? _getOrCreateSheet("Stok", ["Nama", "Warna", "Pcs", "Yard", "Saldo", "Rincian"])
    : SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Stok");
  if (!sheetStok) return;

  var namaClean = String(nama || "").trim();
  var warnaClean = String(warna || "").trim();
  var targetKey = _normKeyStok(namaClean, warnaClean);
  var data = sheetStok.getDataRange().getValues();

  var changePcsNum = parseFloat(pcsChange) || 0;
  var changeYardNum = _roundYard(yardChange);
  var arrIncoming = _parseRincianArr(rincianArr);

  if (actionType === "in") {
    for (var i = 1; i < data.length; i++) {
      if (_normKeyStok(data[i][0], data[i][1]) === targetKey) {
        var rowNum = i + 1;
        var oldPcs = _parseAngkaBackend(data[i][2]);
        var oldYard = _parseAngkaBackend(data[i][3]);
        var currentRincian = _parseRincianArr(data[i][5]);
        var wasSynced = (oldPcs === currentRincian.length);

        var updatedRincian = currentRincian.concat(arrIncoming);
        var newPcs, newYard;
        if (wasSynced && arrIncoming.length > 0) {
          newPcs = updatedRincian.length;
          newYard = _sumRolls(updatedRincian);
        } else {
          newPcs = oldPcs + (arrIncoming.length > 0 ? arrIncoming.length : changePcsNum);
          newYard = _roundYard(oldYard + (arrIncoming.length > 0 ? _sumRolls(arrIncoming) : changeYardNum));
        }

        sheetStok.getRange(rowNum, 3).setValue(newPcs);
        sheetStok.getRange(rowNum, 4).setValue(newYard);
        sheetStok.getRange(rowNum, 6).setValue(JSON.stringify(updatedRincian));
        return;
      }
    }

    var initPcs = arrIncoming.length > 0 ? arrIncoming.length : changePcsNum;
    var initYard = arrIncoming.length > 0 ? _sumRolls(arrIncoming) : changeYardNum;
    sheetStok.appendRow([namaClean, warnaClean, initPcs, initYard, "", JSON.stringify(arrIncoming)]);
    return;
  }

  if (actionType === "out") {
    if (arrIncoming.length === 0) {
      for (var m = 1; m < data.length; m++) {
        if (_normKeyStok(data[m][0], data[m][1]) === targetKey) {
          var rowM = m + 1;
          var curPcs = _parseAngkaBackend(data[m][2]);
          var curYard = _parseAngkaBackend(data[m][3]);
          sheetStok.getRange(rowM, 3).setValue(curPcs - Math.abs(changePcsNum));
          sheetStok.getRange(rowM, 4).setValue(_roundYard(curYard - Math.abs(changeYardNum)));
          return;
        }
      }
      return;
    }

    var remaining = arrIncoming.slice();
    for (var j = 1; j < data.length && remaining.length > 0; j++) {
      if (_normKeyStok(data[j][0], data[j][1]) !== targetKey) continue;

      var rowJ = j + 1;
      var rowOldPcs = _parseAngkaBackend(data[j][2]);
      var rowOldYard = _parseAngkaBackend(data[j][3]);
      var rowRincian = _parseRincianArr(data[j][5]);
      var rowWasSynced = (rowOldPcs === rowRincian.length);

      var removedRolls = [];
      for (var k = remaining.length - 1; k >= 0; k--) {
        var idx = rowRincian.indexOf(remaining[k]);
        if (idx !== -1) {
          removedRolls.push(remaining[k]);
          rowRincian.splice(idx, 1);
          remaining.splice(k, 1);
        }
      }

      if (removedRolls.length > 0) {
        var rowNewPcs, rowNewYard;
        if (rowWasSynced) {
          rowNewPcs = rowRincian.length;
          rowNewYard = _sumRolls(rowRincian);
        } else {
          rowNewPcs = rowOldPcs - removedRolls.length;
          rowNewYard = _roundYard(rowOldYard - _sumRolls(removedRolls));
        }

        sheetStok.getRange(rowJ, 3).setValue(rowNewPcs);
        sheetStok.getRange(rowJ, 4).setValue(rowNewYard);
        sheetStok.getRange(rowJ, 6).setValue(JSON.stringify(rowRincian));
      }
    }
  }
}

function _validasiGulunganStok(newDetails, oldDetails) {
  var sheetStok = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Stok");
  if (!sheetStok) {
    var hasRolls = (newDetails || []).some(function (it) {
      return _parseRincianArr(it && it.rincianYard).length > 0;
    });
    if (!hasRolls) return { isValid: true };
  }

  var pool = _buildStokRollPool();
  if (oldDetails) {
    for (var o = 0; o < oldDetails.length; o++) {
      var oldItem = oldDetails[o];
      if (!oldItem) continue;
      var oldKey = _normKeyStok(oldItem.nama, oldItem.warna);
      var oldRolls = _parseRincianArr(oldItem.rincianYard);
      if (!pool[oldKey]) pool[oldKey] = [];
      pool[oldKey] = pool[oldKey].concat(oldRolls);
    }
  }

  for (var i = 0; i < (newDetails || []).length; i++) {
    var item = newDetails[i];
    if (!item) continue;
    var rincianJual = _parseRincianArr(item.rincianYard);
    if (rincianJual.length === 0) continue;

    var key = _normKeyStok(item.nama, item.warna);
    if (!pool[key]) pool[key] = [];

    var missingRolls = [];
    for (var k = 0; k < rincianJual.length; k++) {
      var idx = pool[key].indexOf(rincianJual[k]);
      if (idx === -1) {
        missingRolls.push(rincianJual[k]);
      } else {
        pool[key].splice(idx, 1);
      }
    }

    if (missingRolls.length > 0) {
      return {
        isValid: false,
        message: `Mohon cek kembali, gulungan ${missingRolls.join(", ")} yard untuk barang ${item.nama} (${item.warna}) tidak ada di gudang!`
      };
    }
  }
  return { isValid: true };
}

// ==========================================
// 8. FUNGSI NOTA PENJUALAN
// ==========================================
function getNotaPenjualanData() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("NotaPenjualan");
  if (!sheet) return [];
  var data = sheet.getDataRange().getDisplayValues();
  data.shift();
  return data;
}

function tambahNotaPenjualan(noNota, tanggal, pelanggan, carabayar, detailJSON, grandTotal, catatan, statusNota, potonganJSON, actor, role) {
  try {
    return _withStokLock(function () {
      var sheet = _getOrCreateSheet("NotaPenjualan", ["No Nota", "Tanggal", "Pelanggan", "Detail Barang", "Grand Total", "Cara Bayar", "Catatan", "Status", "Potongan"]);
      var newDetailsCek = JSON.parse(detailJSON);
      var cekStok = _validasiGulunganStok(newDetailsCek, null);
      if (!cekStok.isValid) return { success: false, message: cekStok.message };

      sheet.appendRow([noNota, tanggal, pelanggan, detailJSON, grandTotal, carabayar, catatan, statusNota, potonganJSON]);

      for (var j = 0; j < newDetailsCek.length; j++) {
        _updateStokDariNota(newDetailsCek[j].nama, newDetailsCek[j].warna, -newDetailsCek[j].pcs, -newDetailsCek[j].yard, newDetailsCek[j].rincianYard, "out");
      }

      syncNotaPenjualanKeKas(noNota, tanggal, carabayar, grandTotal, pelanggan, statusNota, potonganJSON);
      catatHistory(actor, role, `Membuat Nota Penjualan #${noNota} | Pelanggan: ${pelanggan} | Total: Rp ${Number(grandTotal).toLocaleString("id-ID")}`);

      SpreadsheetApp.flush();
      return { success: true };
    });
  } catch (error) {
    return { success: false, message: error.message };
  }
}

function editNotaPenjualan(rowIndex, noNota, tanggal, pelanggan, caraBayar, detailJSON, totalHarga, catatan, statusNota, potonganJSON, actor, role) {
  try {
    return _withStokLock(function () {
      var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("NotaPenjualan");
      if (!sheet) return { success: false, message: "Sheet NotaPenjualan tidak ditemukan!" };

      var rowNumber = parseInt(rowIndex, 10) + 2;
      if (rowNumber < 2 || rowNumber > sheet.getLastRow()) {
        return { success: false, message: "Data nota penjualan tidak ditemukan!" };
      }

      var oldNota = sheet.getRange(rowNumber, 1).getValue();
      var oldDetailJSON = sheet.getRange(rowNumber, 4).getValue();

      var oldDetailsCek = [];
      try { oldDetailsCek = oldDetailJSON ? JSON.parse(oldDetailJSON) : []; } catch (e) {}
      var newDetailsCek = JSON.parse(detailJSON);

      var diffs = _hitungSelisihDetails(oldDetailsCek, newDetailsCek);
      var outRequests = diffs
        .filter(function (d) { return d.addedToNota.length > 0; })
        .map(function (d) { return { nama: d.nama, warna: d.warna, rolls: d.addedToNota }; });

      var cekStok = _validasiRollsDiPool(outRequests, function (missingRolls, nm, wr) {
        return `Mohon cek kembali, gulungan ${missingRolls.join(", ")} yard untuk barang ${nm} (${wr}) tidak ada di gudang!`;
      });
      if (!cekStok.isValid) return { success: false, message: cekStok.message };

      sheet.getRange(rowNumber, 1, 1, 9).setValues([[noNota, tanggal, pelanggan, detailJSON, totalHarga, caraBayar, catatan, statusNota, potonganJSON]]);

      for (var d = 0; d < diffs.length; d++) {
        var diff = diffs[d];
        if (diff.removedFromNota.length > 0) {
          _updateStokDariNota(diff.nama, diff.warna, diff.removedFromNota.length, _sumRolls(diff.removedFromNota), diff.removedFromNota, "in");
        }
        if (diff.addedToNota.length > 0) {
          _updateStokDariNota(diff.nama, diff.warna, -diff.addedToNota.length, -_sumRolls(diff.addedToNota), diff.addedToNota, "out");
        }
        if (diff.legacyPcsDelta !== 0 || diff.legacyYardDelta !== 0) {
          _updateStokDariNota(diff.nama, diff.warna, -diff.legacyPcsDelta, -diff.legacyYardDelta, [], diff.legacyPcsDelta > 0 ? "out" : "in");
        }
      }

      syncNotaPenjualanKeKas(noNota, tanggal, caraBayar, totalHarga, pelanggan, statusNota, potonganJSON);
      catatHistory(actor, role, `Mengedit Nota Penjualan: ${oldNota} -> ${noNota} | Status: ${statusNota}`);

      SpreadsheetApp.flush();
      return { success: true };
    });
  } catch (error) {
    return { success: false, message: error.message };
  }
}

function hapusNotaPenjualan(rowIndex, actor, role) {
  try {
    return _withStokLock(function () {
      var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("NotaPenjualan");
      if (!sheet) return false;

      var rowNumber = parseInt(rowIndex, 10) + 2;
      if (rowNumber < 2 || rowNumber > sheet.getLastRow()) return false;

      var noNota = sheet.getRange(rowNumber, 1).getValue();
      var oldDetailJSON = sheet.getRange(rowNumber, 4).getValue();

      if (oldDetailJSON) {
        try {
          var oldDetails = JSON.parse(oldDetailJSON);
          for (var i = 0; i < oldDetails.length; i++) {
            _updateStokDariNota(oldDetails[i].nama, oldDetails[i].warna, oldDetails[i].pcs, oldDetails[i].yard, oldDetails[i].rincianYard, "in");
          }
        } catch (e) {
          Logger.log("Gagal mengembalikan stok: " + e.message);
        }
      }

      hapusKasTerkaitNota(noNota);
      sheet.deleteRow(rowNumber);
      catatHistory(actor, role, `Menghapus Nota Penjualan: #${noNota}`);

      SpreadsheetApp.flush();
      return true;
    });
  } catch (err) {
    Logger.log("Error hapusNotaPenjualan: " + err.message);
    return false;
  }
}

// ==========================================
// 9. FUNGSI NOTA PEMBELIAN
// ==========================================
function getNotaPembelianData() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("NotaPembelian");
  if (!sheet) return [];
  var data = sheet.getDataRange().getDisplayValues();
  data.shift();
  return data;
}

function tambahNotaPembelian(noNota, tanggal, supplier, jatuhTempo, detailJSON, totalHarga, catatan, statusNota, biayaKirim, armada, sumberKas, tanggalLunas, actor, role) {
  try {
    return _withStokLock(function () {
      var sheet = _getOrCreateSheet("NotaPembelian", ["No. Nota", "Tanggal", "Nama Supplier", "Detail Barang", "Total Harga", "Jatuh Tempo", "Catatan", "Status", "Biaya Kirim", "Armada", "Sumber Kas", "Tanggal Lunas"]);
      var details = JSON.parse(detailJSON);

      sheet.appendRow([noNota, tanggal, supplier, detailJSON, totalHarga, jatuhTempo, catatan, statusNota, biayaKirim, armada, sumberKas, tanggalLunas || ""]);

      for (var i = 0; i < details.length; i++) {
        _updateStokDariNota(details[i].nama, details[i].warna, details[i].pcs, details[i].yard, details[i].rincianYard, "in");
      }

      syncNotaPembelianKeKas(noNota, tanggal, sumberKas, totalHarga, supplier, statusNota, tanggalLunas);
      catatHistory(actor, role, `Membuat Nota Pembelian: ${noNota} | Supplier: ${supplier} | Total: Rp ${totalHarga}`);
      SpreadsheetApp.flush();
      return { success: true };
    });
  } catch (error) {
    return { success: false, message: error.message };
  }
}

function editNotaPembelian(rowIndex, noNota, tanggal, supplier, jatuhTempo, detailJSON, totalHarga, catatan, statusNota, biayaKirim, armada, sumberKas, tanggalLunas, actor, role) {
  try {
    return _withStokLock(function () {
      var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("NotaPembelian");
      if (!sheet) return { success: false, message: "Sheet NotaPembelian tidak ditemukan!" };

      var rowNumber = parseInt(rowIndex, 10) + 2;
      if (rowNumber < 2 || rowNumber > sheet.getLastRow()) {
        return { success: false, message: "Data nota pembelian tidak ditemukan!" };
      }

      var oldNota = sheet.getRange(rowNumber, 1).getValue();
      var oldDetailJSON = sheet.getRange(rowNumber, 4).getValue();

      var oldDetails = [];
      try { oldDetails = oldDetailJSON ? JSON.parse(oldDetailJSON) : []; } catch (e) {}
      var newDetails = JSON.parse(detailJSON);

      var diffs = _hitungSelisihDetails(oldDetails, newDetails);
      var outRequests = diffs
        .filter(function (d) { return d.removedFromNota.length > 0; })
        .map(function (d) { return { nama: d.nama, warna: d.warna, rolls: d.removedFromNota }; });

      var cekStok = _validasiRollsDiPool(outRequests, function (missingRolls, nm, wr) {
        return `Gagal mengubah nota pembelian! Gulungan ${missingRolls.join(", ")} yard untuk barang ${nm} (${wr}) sudah terjual atau tidak ada di stok gudang.`;
      });
      if (!cekStok.isValid) return { success: false, message: cekStok.message };

      sheet.getRange(rowNumber, 1, 1, 12).setValues([[noNota, tanggal, supplier, detailJSON, totalHarga, jatuhTempo, catatan, statusNota, biayaKirim, armada, sumberKas, tanggalLunas || ""]]);

      for (var d = 0; d < diffs.length; d++) {
        var diff = diffs[d];
        if (diff.removedFromNota.length > 0) {
          _updateStokDariNota(diff.nama, diff.warna, -diff.removedFromNota.length, -_sumRolls(diff.removedFromNota), diff.removedFromNota, "out");
        }
        if (diff.addedToNota.length > 0) {
          _updateStokDariNota(diff.nama, diff.warna, diff.addedToNota.length, _sumRolls(diff.addedToNota), diff.addedToNota, "in");
        }
        if (diff.legacyPcsDelta !== 0 || diff.legacyYardDelta !== 0) {
          _updateStokDariNota(diff.nama, diff.warna, diff.legacyPcsDelta, diff.legacyYardDelta, [], diff.legacyPcsDelta >= 0 ? "in" : "out");
        }
      }

      syncNotaPembelianKeKas(noNota, tanggal, sumberKas, totalHarga, supplier, statusNota, tanggalLunas);
      catatHistory(actor, role, `Mengedit Nota Pembelian: ${oldNota} -> ${noNota}`);
      SpreadsheetApp.flush();
      return { success: true };
    });
  } catch (error) {
    return { success: false, message: error.message };
  }
}

function hapusNotaPembelian(rowIndex, actor, role) {
  try {
    return _withStokLock(function () {
      var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("NotaPembelian");
      if (!sheet) return { success: false, message: "Sheet NotaPembelian tidak ditemukan!" };

      var rowNumber = parseInt(rowIndex, 10) + 2;
      if (rowNumber < 2 || rowNumber > sheet.getLastRow()) {
        return { success: false, message: "Data nota pembelian tidak ditemukan!" };
      }

      var noNota = sheet.getRange(rowNumber, 1).getValue();
      var oldDetailJSON = sheet.getRange(rowNumber, 4).getValue();

      var oldDetails = [];
      try { oldDetails = oldDetailJSON ? JSON.parse(oldDetailJSON) : []; } catch (e) {}

      var diffs = _hitungSelisihDetails(oldDetails, []);
      var outRequests = diffs
        .filter(function (d) { return d.removedFromNota.length > 0; })
        .map(function (d) { return { nama: d.nama, warna: d.warna, rolls: d.removedFromNota }; });

      var cekStok = _validasiRollsDiPool(outRequests, function (missingRolls, nm, wr) {
        return `Gagal menghapus nota pembelian! Gulungan ${missingRolls.join(", ")} yard untuk barang ${nm} (${wr}) sudah terjual atau tidak ada di stok gudang.`;
      });
      if (!cekStok.isValid) return { success: false, message: cekStok.message };

      for (var i = 0; i < oldDetails.length; i++) {
        _updateStokDariNota(oldDetails[i].nama, oldDetails[i].warna, -oldDetails[i].pcs, -oldDetails[i].yard, oldDetails[i].rincianYard, "out");
      }

      hapusKasTerkaitNotaBeli(noNota);
      sheet.deleteRow(rowNumber);
      catatHistory(actor, role, `Menghapus Nota Pembelian: ${noNota}`);
      SpreadsheetApp.flush();
      return { success: true };
    });
  } catch (error) {
    return { success: false, message: error.message };
  }
}

function getDetailRincianStok(namaBarang, warnaBarang) {
  var sheetStok = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Stok");
  if (!sheetStok) return [];

  var data = sheetStok.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] == namaBarang && data[i][1] == warnaBarang) {
      try {
        var rincianArr = JSON.parse(data[i][5] || "[]");
        rincianArr.sort(function (a, b) { return a - b; });
        return rincianArr;
      } catch (e) {
        return [];
      }
    }
  }
  return [];
}

// ==========================================
// 10. FUNGSI SUPPLIER
// ==========================================
function getSupplierData() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Supplier");
  if (!sheet) return [];
  var data = sheet.getDataRange().getValues();
  data.shift();
  return data;
}

function tambahSupplier(nama, nohp, actor, role) {
  var sheet = _getOrCreateSheet("Supplier", ["Nama Supplier", "No HP"]);
  sheet.appendRow([nama, nohp]);
  catatHistory(actor, role, `Menambahkan Supplier: ${nama}`);
  return true;
}

function editSupplier(rowIndex, nama, nohp, actor, role) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Supplier");
  if (!sheet) return false;

  var rowNumber = rowIndex + 2;
  var oldVals = sheet.getRange(rowNumber, 1, 1, 2).getValues()[0];
  var ubah = [];
  if (oldVals[0] != nama) ubah.push(`Nama: ${oldVals[0]} -> ${nama}`);
  if (oldVals[1] != nohp) ubah.push(`No HP: ${oldVals[1]} -> ${nohp}`);

  var detail = `Mengedit Supplier '${oldVals[0]}'` + (ubah.length > 0 ? ` | Perubahan: [${ubah.join(", ")}]` : "");
  sheet.getRange(rowNumber, 1, 1, 2).setValues([[nama, nohp]]);
  catatHistory(actor, role, detail);
  return true;
}

function hapusSupplier(rowIndex, actor, role) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Supplier");
  if (!sheet) return false;
  var rowNumber = rowIndex + 2;
  var namaItem = sheet.getRange(rowNumber, 1).getValue();
  sheet.deleteRow(rowNumber);
  catatHistory(actor, role, `Menghapus Supplier: ${namaItem}`);
  return true;
}

// ==========================================
// 11. FUNGSI RETUR
// ==========================================
function getReturData() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Retur");
  if (!sheet) return [];
  var data = sheet.getDataRange().getDisplayValues();
  data.shift();
  return data;
}

function cariDataNotaPenjualan(noNota) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("NotaPenjualan");
  if (!sheet) return { success: false, message: "Sheet NotaPenjualan belum ada." };

  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (data[i][0].toString().toLowerCase() === noNota.toString().toLowerCase()) {
      return { 
        success: true, 
        pelanggan: data[i][2], 
        detailJSON: data[i][3],
        grandTotal: data[i][4],
        potonganJSON: data[i][8] || "" // Mengirimkan data potongan diskon nota
      };
    }
  }
  return { success: false, message: "No. Nota tidak ditemukan di Data Penjualan!" };
}

function tambahReturPelanggan(noRetur, tanggal, noNota, pelanggan, detailReturJSON, status, actor, role) {
  var sheet = _getOrCreateSheet("Retur", ["No. Retur", "Tanggal", "Jenis Retur", "No. Referensi (Nota)", "Pihak Terkait", "Detail Barang", "Status"]);
  sheet.appendRow([noRetur, tanggal, "Retur Pelanggan", noNota, pelanggan, detailReturJSON, status]);
  catatHistory(actor, role, `Membuat Retur Pelanggan: ${noRetur} | Dari Nota: ${noNota} | Status: ${status}`);
  return true;
}

function editReturPelanggan(rowIndex, noRetur, tanggal, noNota, pelanggan, detailReturJSON, status, actor, role) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Retur");
  if (!sheet) return false;
  var rowNumber = rowIndex + 2;
  var oldNoRetur = sheet.getRange(rowNumber, 1).getValue();

  sheet.getRange(rowNumber, 1, 1, 7).setValues([[noRetur, tanggal, "Retur Pelanggan", noNota, pelanggan, detailReturJSON, status]]);
  catatHistory(actor, role, `Mengedit Retur Pelanggan: ${oldNoRetur} -> ${noRetur} | Status: ${status}`);
  return true;
}

function hapusRetur(rowIndex, actor, role) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Retur");
  if (!sheet) return false;
  var rowNumber = rowIndex + 2;
  var noRetur = sheet.getRange(rowNumber, 1).getValue();
  sheet.deleteRow(rowNumber);
  catatHistory(actor, role, `Menghapus Data Retur: ${noRetur}`);
  return true;
}

function editStatusReturBanyak(arrayIndex, statusBaru, actor, role) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Retur");
  if (!sheet) return false;

  for (var i = 0; i < arrayIndex.length; i++) {
    sheet.getRange(parseInt(arrayIndex[i]) + 2, 7).setValue(statusBaru);
  }
  catatHistory(actor, role, `Mengupdate Massal Status Retur (${arrayIndex.length} data) menjadi: ${statusBaru}`);
  return true;
}

function hapusReturBanyak(arrayIndex, actor, role) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Retur");
  if (!sheet) return false;

  var indices = arrayIndex.map(Number).sort(function (a, b) { return b - a; });
  for (var i = 0; i < indices.length; i++) {
    sheet.deleteRow(indices[i] + 2);
  }
  catatHistory(actor, role, `Menghapus Massal Data Retur (${indices.length} data)`);
  return true;
}

// ==========================================
// 12. FUNGSI KAS
// ==========================================
function getKasData() {
  try {
    var sheet = _getOrCreateSheet("Kas", ["Tanggal", "Sumber", "Jenis", "Kategori", "Nominal", "Keterangan", "Tujuan"]);
    var headers = sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), 1)).getValues()[0];
    if (headers.indexOf("Kategori") === -1) {
      sheet.insertColumnBefore(4);
      sheet.getRange(1, 4).setValue("Kategori").setFontWeight("bold");
    }

    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) return [];
    return sheet.getRange(2, 1, lastRow - 1, 7).getDisplayValues();
  } catch (err) {
    Logger.log("Error getKasData: " + err.message);
    return [];
  }
}

function tambahKas(tanggal, sumber, jenis, kategori, nominal, keterangan, tujuan, actor, role) {
  try {
    if (String(role).toLowerCase() !== "admin") {
      return { success: false, message: "Akses ditolak! Hanya Admin yang berwenang." };
    }
    var sheet = _getOrCreateSheet("Kas", ["Tanggal", "Sumber", "Jenis", "Kategori", "Nominal", "Keterangan", "Tujuan"]);
    var nominalAngka = Number(String(nominal).replace(/[^0-9.-]+/g, "")) || 0;
    var targetTujuan = jenis === "Transfer" ? tujuan || "" : "";
    var kat = kategori || "Keperluan Toko";

    sheet.appendRow([tanggal, sumber, jenis, kat, nominalAngka, keterangan || "-", targetTujuan]);

    var catatanHist = jenis === "Transfer"
      ? `Transfer Kas: ${sumber} -> ${targetTujuan} (Rp ${nominalAngka.toLocaleString("id-ID")})`
      : `Menambah Kas: [${jenis}] (${kat}) ${sumber} - Rp ${nominalAngka.toLocaleString("id-ID")} (${keterangan || "-"})`;

    catatHistory(actor, role, catatanHist);
    SpreadsheetApp.flush();
    return { success: true };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function editKas(rowIndex, tanggal, sumber, jenis, kategori, nominal, keterangan, tujuan, actor, role) {
  try {
    if (String(role).toLowerCase() !== "admin") {
      return { success: false, message: "Akses ditolak! Hanya Admin yang berwenang." };
    }
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Kas");
    if (!sheet) return { success: false, message: "Sheet Kas tidak ditemukan." };

    var rowNumber = parseInt(rowIndex) + 2;
    var nominalAngka = Number(String(nominal).replace(/[^0-9.-]+/g, "")) || 0;
    var targetTujuan = jenis === "Transfer" ? tujuan || "" : "";
    var kat = kategori || "Keperluan Toko";

    sheet.getRange(rowNumber, 1, 1, 7).setValues([[tanggal, sumber, jenis, kat, nominalAngka, keterangan || "-", targetTujuan]]);
    catatHistory(actor, role, `Mengedit Kas baris ke-${rowIndex + 1}: [${jenis}] (${kat}) ${sumber} - Rp ${nominalAngka.toLocaleString("id-ID")}`);
    SpreadsheetApp.flush();
    return { success: true };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function hapusKas(rowIndex, actor, role) {
  if (String(role).toLowerCase() !== "admin") {
    return { success: false, message: "Akses ditolak! Hanya Admin yang berwenang." };
  }
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Kas");
  if (!sheet) return { success: false, message: "Sheet Kas tidak ditemukan." };

  var rowNumber = parseInt(rowIndex) + 2;
  sheet.deleteRow(rowNumber);
  catatHistory(actor, role, `Menghapus Kas baris ke-${rowIndex + 1}`);
  return { success: true };
}

function syncNotaPenjualanKeKas(noNota, tanggal, caraBayar, nominal, pelanggan, status, potonganJSON) {
  try {
    var sheetKas = _getOrCreateSheet("Kas", ["Tanggal", "Sumber", "Jenis", "Kategori", "Nominal", "Keterangan", "Tujuan"]);
    var akunKasValid = ["Cash", "BCA_Handi", "BCA_Kristian_G", "BCA_Kristian_T", "BRI_Kristian", "Handi", "Koko_Giro", "Koko_Tahapan", "Koko_BRI"];
    var statusBersih = String(status).trim().toLowerCase();
    var isKasValid = akunKasValid.indexOf(caraBayar) !== -1;

    var lastRow = sheetKas.getLastRow();
    var prefixKet = "Penjualan Nota #" + noNota;
    var targetRow = -1;

    if (lastRow > 1) {
      var listKet = sheetKas.getRange(2, 6, lastRow - 1, 1).getValues();
      for (var i = 0; i < listKet.length; i++) {
        if (String(listKet[i][0]).indexOf(prefixKet) === 0) {
          targetRow = i + 2;
          break;
        }
      }
    }

    var extraData = {};
    try { if (potonganJSON) extraData = JSON.parse(potonganJSON); } catch (e) {}

    var nominalUangMasuk = 0;
    var tanggalKas = (extraData.tanggalLunas && String(extraData.tanggalLunas).trim() !== "") ? extraData.tanggalLunas : tanggal;

    if (statusBersih === "lunas" && isKasValid) {
      nominalUangMasuk = Number(String(nominal).replace(/[^0-9.-]+/g, "")) || 0;
      var ketBaru = prefixKet + " (" + pelanggan + ")";
      var payload = [[tanggalKas, caraBayar, "Pendapatan", "Penjualan", nominalUangMasuk, ketBaru, ""]];
      if (targetRow !== -1) sheetKas.getRange(targetRow, 1, 1, 7).setValues(payload);
      else sheetKas.appendRow(payload[0]);
    } else if (statusBersih === "titip" && isKasValid) {
      nominalUangMasuk = parseFloat(extraData.nominalTitip) || 0;
      if (nominalUangMasuk > 0) {
        var ketBaruTitip = prefixKet + " - Titip/DP (" + pelanggan + ")";
        var payloadTitip = [[tanggalKas, caraBayar, "Pendapatan", "Penjualan", nominalUangMasuk, ketBaruTitip, ""]];
        if (targetRow !== -1) sheetKas.getRange(targetRow, 1, 1, 7).setValues(payloadTitip);
        else sheetKas.appendRow(payloadTitip[0]);
      } else if (targetRow !== -1) {
        sheetKas.deleteRow(targetRow);
      }
    } else if (targetRow !== -1) {
      sheetKas.deleteRow(targetRow);
    }
  } catch (err) {
    Logger.log("Gagal sinkron kas: " + err.message);
  }
}

function hapusKasTerkaitNota(noNota) {
  try {
    var sheetKas = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Kas");
    if (!sheetKas) return;
    var lastRow = sheetKas.getLastRow();
    if (lastRow <= 1) return;

    var prefixKet = "Penjualan Nota #" + noNota;
    var listKet = sheetKas.getRange(2, 6, lastRow - 1, 1).getValues();
    for (var i = listKet.length - 1; i >= 0; i--) {
      if (String(listKet[i][0] || "").trim().indexOf(prefixKet) === 0) {
        sheetKas.deleteRow(i + 2);
      }
    }
  } catch (err) {
    Logger.log("Gagal menghapus kas terkait nota: " + err.message);
  }
}

function syncNotaPembelianKeKas(noNota, tanggal, sumberKas, nominal, supplier, status, tanggalLunas) {
  try {
    var sheetKas = _getOrCreateSheet("Kas", ["Tanggal", "Sumber", "Jenis", "Kategori", "Nominal", "Keterangan", "Tujuan"]);
    var akunKasValid = ["Cash", "BCA_Handi", "BCA_Kristian_G", "BCA_Kristian_T", "BRI_Kristian"];
    var statusBersih = String(status).trim().toLowerCase();
    var isKasValid = akunKasValid.indexOf(sumberKas) !== -1;

    var lastRow = sheetKas.getLastRow();
    var prefixKet = "Pembelian Nota #" + noNota;
    var targetRow = -1;

    if (lastRow > 1) {
      var listKet = sheetKas.getRange(2, 6, lastRow - 1, 1).getValues();
      for (var i = 0; i < listKet.length; i++) {
        if (String(listKet[i][0]).indexOf(prefixKet) === 0) {
          targetRow = i + 2;
          break;
        }
      }
    }

    if (statusBersih === "lunas" && isKasValid) {
      var nominalKeluar = Number(String(nominal).replace(/[^0-9.-]+/g, "")) || 0;
      // Gunakan tanggal value dari 'Tanggal Lunas' untuk pencatatan di Kas
      var tanggalKas = (tanggalLunas && String(tanggalLunas).trim() !== "") ? tanggalLunas : tanggal;
      var rowKas = [tanggalKas, sumberKas, "Pengeluaran", "Pembayaran Utang Usaha", nominalKeluar, prefixKet + " (" + supplier + ")", ""];
      if (targetRow !== -1) sheetKas.getRange(targetRow, 1, 1, 7).setValues([rowKas]);
      else sheetKas.appendRow(rowKas);
    } else if (targetRow !== -1) {
      sheetKas.deleteRow(targetRow);
    }
  } catch (err) {
    Logger.log("Gagal sinkron kas pembelian: " + err.message);
  }
}

function hapusKasTerkaitNotaBeli(noNota) {
  try {
    var sheetKas = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Kas");
    if (!sheetKas) return;
    var lastRow = sheetKas.getLastRow();
    if (lastRow <= 1) return;

    var prefixKet = "Pembelian Nota #" + noNota;
    var listKet = sheetKas.getRange(2, 6, lastRow - 1, 1).getValues();
    for (var i = listKet.length - 1; i >= 0; i--) {
      if (String(listKet[i][0] || "").trim().indexOf(prefixKet) === 0) {
        sheetKas.deleteRow(i + 2);
      }
    }
  } catch(err) {
    Logger.log("Gagal hapus kas nota beli: " + err.message);
  }
}

// ==========================================
// 13. FUNGSI ABSENSI
// ==========================================
function getAbsensiData(filterPeriode) {
  var sheet = _getOrCreateSheet("Absensi", ["Tanggal", "Nama Karyawan", "Role", "Status Kehadiran", "Keterangan", "Waktu Input"]);
  var data = sheet.getDataRange().getDisplayValues();
  data.shift();

  if (filterPeriode && filterPeriode.trim() !== "") {
    var filterClean = filterPeriode.trim();
    return data.filter(function (row) {
      return filterClean.length === 7 ? row[0].indexOf(filterClean) === 0 : row[0] === filterClean;
    });
  }
  return data;
}

function cekAbsensiHarianUser(namaUser, tanggalTarget) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Absensi");
  var tglCek = tanggalTarget || Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");

  if (!sheet) return { sudahAbsen: false, tanggal: tglCek };

  var data = sheet.getDataRange().getDisplayValues();
  for (var i = data.length - 1; i >= 1; i--) {
    if (data[i][0] === tglCek && data[i][1] === namaUser) {
      return {
        sudahAbsen: true,
        tanggal: tglCek,
        status: data[i][3],
        keterangan: data[i][4],
        waktuInput: data[i][5]
      };
    }
  }
  return { sudahAbsen: false, tanggal: tglCek };
}

function simpanAbsensiHarian(tanggalMulai, tanggalSelesai, status, keterangan, actor, role) {
  try {
    var sheet = _getOrCreateSheet("Absensi", ["Tanggal", "Nama Karyawan", "Role", "Status Kehadiran", "Keterangan", "Waktu Input"]);
    var now = new Date();
    var tglHariIni = Utilities.formatDate(now, Session.getScriptTimeZone(), "yyyy-MM-dd");
    var jamSubmit = Utilities.formatDate(now, Session.getScriptTimeZone(), "HH:mm:ss");

    var ketFinal = keterangan && keterangan.trim() !== "" ? keterangan.trim() : "-";
    var tglAwal = tanggalMulai ? tanggalMulai.trim() : tglHariIni;
    var tglAkhir = (status === "Izin" || status === "Cuti") && tanggalSelesai ? tanggalSelesai.trim() : tglAwal;

    if (status === "Hadir" && tglAwal !== tglHariIni) {
      return { success: false, message: "Status 'Hadir' hanya berlaku untuk hari ini!" };
    }

    var dStart = new Date(tglAwal);
    var dEnd = new Date(tglAkhir);
    if (dEnd < dStart) {
      return { success: false, message: "Tanggal selesai tidak boleh mendahului tanggal mulai!" };
    }

    var data = sheet.getDataRange().getDisplayValues();
    var listTanggalInput = [];
    var cur = new Date(dStart);

    while (cur <= dEnd) {
      var strTgl = Utilities.formatDate(cur, Session.getScriptTimeZone(), "yyyy-MM-dd");
      for (var i = 1; i < data.length; i++) {
        if (data[i][0] === strTgl && data[i][1] === actor) {
          return {
            success: false,
            message: `Gagal! Anda sudah memiliki catatan presensi/izin pada tanggal ${strTgl}!`
          };
        }
      }
      listTanggalInput.push(strTgl);
      cur.setDate(cur.getDate() + 1);
    }

    for (var j = 0; j < listTanggalInput.length; j++) {
      sheet.appendRow([listTanggalInput[j], actor, role, status, ketFinal, jamSubmit]);
    }

    var infoRange = listTanggalInput.length > 1 ? `[${tglAwal} s/d ${tglAkhir}]` : `[${tglAwal}]`;
    catatHistory(actor, role, `Submit Absensi ${infoRange}: (${status}) - ${ketFinal}`);
    SpreadsheetApp.flush();

    return {
      success: true,
      message: listTanggalInput.length > 1
        ? `Pengajuan ${status} dari tanggal ${tglAwal} s/d ${tglAkhir} (${listTanggalInput.length} hari) berhasil disimpan.`
        : `Absensi untuk tanggal ${tglAwal} (${status}) berhasil disimpan.`
    };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function getAbsensiDataRange(tglMulai, tglSelesai) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Absensi");
  if (!sheet) return [];
  var data = sheet.getDataRange().getDisplayValues();
  data.shift();

  if (!tglMulai && !tglSelesai) return data;
  return data.filter(function (row) {
    var tglRow = (row[0] || "").trim();
    if (tglMulai && tglSelesai) return tglRow >= tglMulai && tglRow <= tglSelesai;
    if (tglMulai) return tglRow >= tglMulai;
    if (tglSelesai) return tglRow <= tglSelesai;
    return true;
  });
}

// ==========================================
// 14. FUNGSI KASBON
// ==========================================
function getKasbonData() {
  var sheet = _getOrCreateSheet("Kasbon", ["Tanggal", "Nama Peminjam", "Jenis", "Nominal", "Keterangan"]);
  var data = sheet.getDataRange().getDisplayValues();
  data.shift();
  return data;
}

function tambahKasbon(tanggal, nama, jenis, nominal, keterangan, actor, role) {
  try {
    var sheet = _getOrCreateSheet("Kasbon", ["Tanggal", "Nama Peminjam", "Jenis", "Nominal", "Keterangan"]);
    var nominalAngka = Number(String(nominal).replace(/[^0-9.-]+/g, "")) || 0;
    var jenisFinal = jenis === "Bayar" ? "Bayar" : "Pinjam";

    sheet.appendRow([tanggal, nama, jenisFinal, nominalAngka, keterangan || "-"]);
    catatHistory(actor, role, `Catat Kasbon [${jenisFinal}]: ${nama} - Rp ${nominalAngka.toLocaleString("id-ID")} (${keterangan || "-"})`);
    SpreadsheetApp.flush();
    return { success: true };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function editKasbon(rowIndex, tanggal, nama, jenis, nominal, keterangan, actor, role) {
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Kasbon");
    if (!sheet) return { success: false, message: "Sheet Kasbon tidak ditemukan." };

    var rowNumber = parseInt(rowIndex) + 2;
    var nominalAngka = Number(String(nominal).replace(/[^0-9.-]+/g, "")) || 0;
    var jenisFinal = jenis === "Bayar" ? "Bayar" : "Pinjam";

    sheet.getRange(rowNumber, 1, 1, 5).setValues([[tanggal, nama, jenisFinal, nominalAngka, keterangan || "-"]]);
    catatHistory(actor, role, `Mengedit Kasbon: [${jenisFinal}] ${nama} - Rp ${nominalAngka.toLocaleString("id-ID")}`);
    SpreadsheetApp.flush();
    return { success: true };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function hapusKasbon(rowIndex, actor, role) {
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Kasbon");
    if (!sheet) return { success: false, message: "Sheet Kasbon tidak ditemukan." };

    var rowNumber = parseInt(rowIndex) + 2;
    var rowData = sheet.getRange(rowNumber, 2, 1, 3).getValues()[0];
    sheet.deleteRow(rowNumber);
    catatHistory(actor, role, `Menghapus Transaksi Kasbon: [${rowData[1]}] ${rowData[0]} (Rp ${Number(rowData[2]).toLocaleString("id-ID")})`);
    SpreadsheetApp.flush();
    return { success: true };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function editStatusKasbonBanyak(arrayIndex, statusBaru, actor, role) {
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Kasbon");
    if (!sheet) return { success: false, message: "Sheet Kasbon tidak ditemukan!" };

    var nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");
    var tglLunasVal = statusBaru === "Lunas" ? nowStr : "-";

    for (var i = 0; i < arrayIndex.length; i++) {
      var rowNumber = parseInt(arrayIndex[i]) + 2;
      sheet.getRange(rowNumber, 5, 1, 2).setValues([[statusBaru, tglLunasVal]]);
    }

    catatHistory(actor, role, `Mengupdate Massal Status Kasbon (${arrayIndex.length} data) menjadi: ${statusBaru}`);
    SpreadsheetApp.flush();
    return { success: true };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function hapusKasbonBanyak(arrayIndex, actor, role) {
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Kasbon");
    if (!sheet) return { success: false, message: "Sheet Kasbon tidak ditemukan." };

    var indices = arrayIndex.map(Number).sort(function (a, b) { return b - a; });
    for (var i = 0; i < indices.length; i++) {
      sheet.deleteRow(indices[i] + 2);
    }

    catatHistory(actor, role, `Menghapus Massal Data Kasbon (${indices.length} data)`);
    SpreadsheetApp.flush();
    return { success: true };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function BERESKAN_DATABASE_STOK() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Stok");
  if (!sheet) return;
  var data = sheet.getDataRange().getValues();

  for (var i = 1; i < data.length; i++) {
    var colE = data[i][4] ? data[i][4].toString() : "";
    if (colE.indexOf("[") !== -1) {
      sheet.getRange(i + 1, 6).setValue(colE);
      sheet.getRange(i + 1, 5).setValue("");
    }
  }
}

// ==========================================
// 15. FUNGSI LAPORAN LABA RUGI
// ==========================================
function getLaporanLabaRugi(periodeTahunBulan) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetJual = ss.getSheetByName("NotaPenjualan");
    var sheetBarang = ss.getSheetByName("Barang");
    var sheetRetur = ss.getSheetByName("Retur");
    var sheetKas = ss.getSheetByName("Kas");

    var mapHPP = {};
    if (sheetBarang) {
      var dBarang = sheetBarang.getDataRange().getValues();
      for (var b = 1; b < dBarang.length; b++) {
        var nm = (dBarang[b][0] || "").toString().trim();
        mapHPP[nm] = _parseAngkaBackend(dBarang[b][2]);
      }
    }

    var penjualanBruto = 0;
    var totalDiskon = 0;
    var totalHPP = 0;
    var totalYardJual = 0;
    var totalPcsJual = 0;
    var rincianBarangJual = {};

    if (sheetJual) {
      var dJual = sheetJual.getDataRange().getDisplayValues();
      for (var j = 1; j < dJual.length; j++) {
        var tglJual = (dJual[j][1] || "").toString().trim();
        var matchPeriode = (!periodeTahunBulan || periodeTahunBulan === "all") ? true : tglJual.indexOf(periodeTahunBulan) === 0;

        if (matchPeriode) {
          var grandTotalNota = Number(String(dJual[j][4]).replace(/[^0-9.-]+/g, "")) || 0;
          var diskonNota = 0;

          if (dJual[j][8]) {
            try {
              var pot = JSON.parse(dJual[j][8]);
              if (pot && pot.totalDiskon) diskonNota = parseFloat(pot.totalDiskon) || 0;
            } catch (e) {}
          }

          totalDiskon += diskonNota;
          // Penjualan Bruto murni sebelum dipotong diskon:
          penjualanBruto += (grandTotalNota + diskonNota);

          var items = [];
          try { items = JSON.parse(dJual[j][3]); } catch (e) {}
          items.forEach(function (it) {
            var namaItem = (it.nama || "").toString().trim();
            var yd = parseFloat(it.yard) || 0;
            var pc = parseFloat(it.pcs) || 0;
            var hppSatuan = mapHPP[namaItem] || 0;
            var subHpp = yd * hppSatuan;

            totalHPP += subHpp;
            totalYardJual += yd;
            totalPcsJual += pc;

            if (!rincianBarangJual[namaItem]) {
              rincianBarangJual[namaItem] = { yard: 0, pcs: 0, omset: 0, hpp: 0 };
            }
            rincianBarangJual[namaItem].yard += yd;
            rincianBarangJual[namaItem].pcs += pc;
            rincianBarangJual[namaItem].omset += yd * (parseFloat(it.harga) || 0);
            rincianBarangJual[namaItem].hpp += subHpp;
          });
        }
      }
    }

    var totalNilaiRetur = 0;
    var totalYardRetur = 0;
    var totalHPPRetur = 0; // HPP Modal kain yang dikembalikan ke gudang
    if (sheetRetur) {
      var dRetur = sheetRetur.getDataRange().getDisplayValues();
      for (var r = 1; r < dRetur.length; r++) {
        var tglRetur = (dRetur[r][1] || "").toString().trim();
        var jenisRetur = (dRetur[r][2] || "").toString().trim();
        var matchRetur = (!periodeTahunBulan || periodeTahunBulan === "all") ? true : tglRetur.indexOf(periodeTahunBulan) === 0;

        if (matchRetur && jenisRetur === "Retur Pelanggan") {
          var detailsRetur = [];
          try { detailsRetur = JSON.parse(dRetur[r][5]); } catch (e) {}
          detailsRetur.forEach(function (dr) {
            var ydR = parseFloat(dr.yardRetur) || 0;
            var hgR = parseFloat(dr.harga) || 0;
            var diskonR = parseFloat(dr.diskon) || 0;
            var nmR = (dr.nama || "").toString().trim();
            var hppSatuanR = mapHPP[nmR] || 0;

            // Mengambil Grand Total Netto setelah potongan diskon
            var nilaiReturNetto = (dr.totalNetto !== undefined && dr.totalNetto !== null)
              ? (parseFloat(dr.totalNetto) || 0)
              : Math.max(0, (ydR * hgR) - diskonR);

            totalNilaiRetur += nilaiReturNetto;
            totalYardRetur += ydR;
            totalHPPRetur += ydR * hppSatuanR; // Akumulasi modal HPP kain retur
          });
        }
      }
    }

    var bebanOperasionalMap = {};
    var totalBebanOperasional = 0;
    if (sheetKas) {
      var dKas = sheetKas.getDataRange().getDisplayValues();
      for (var k = 1; k < dKas.length; k++) {
        var tglKas = (dKas[k][0] || "").toString().trim();
        var jenisKas = (dKas[k][2] || "").toString().trim();
        var kategoriKas = (dKas[k].length >= 7 ? dKas[k][3] : "Lain-lain") || "Lain-lain";
        var nominalKas = parseFloat(String((dKas[k].length >= 7 ? dKas[k][4] : dKas[k][3]) || "0").replace(/[^0-9.-]+/g, "")) || 0;
        var matchKas = (!periodeTahunBulan || periodeTahunBulan === "all") ? true : tglKas.indexOf(periodeTahunBulan) === 0;

        if (matchKas && jenisKas === "Pengeluaran") {
          // "Cicilan", "Ekspedisi", dan "Prive" dikecualikan dari beban operasional toko
          if (["-", "Balancing", "Pembayaran", "Pembayaran Utang Usaha", "Cicilan", "Ekspedisi", "Prive"].indexOf(kategoriKas) === -1) {
            bebanOperasionalMap[kategoriKas] = (bebanOperasionalMap[kategoriKas] || 0) + nominalKas;
            totalBebanOperasional += nominalKas;
          }
        }
      }
    }

    // 1. Yard riil efektif terjual (setelah dikurangi kain retur)
    var yardTerjualBersih = Math.max(0, totalYardJual - totalYardRetur);

    // 2. Biaya Pokok Kain Bersih (Modal kain terjual dikurangi modal kain yang balik ke gudang)
    var biayaPokokKain = Math.max(0, totalHPP - totalHPPRetur);

    // 3. Biaya Ekspedisi HPP dihitung hanya dari Yard riil yang terjual
    var biayaEkspedisiHPP = Math.round(yardTerjualBersih * 200);
    var totalHPPFinal = biayaPokokKain + biayaEkspedisiHPP;

    var penjualanBersih = penjualanBruto - totalDiskon - totalNilaiRetur;
    var labaKotor = penjualanBersih - totalHPPFinal;
    var labaBersihOperasional = labaKotor - totalBebanOperasional;

    return {
      success: true,
      periode: periodeTahunBulan,
      penjualanBruto: penjualanBruto,
      totalDiskon: totalDiskon,
      totalNilaiRetur: totalNilaiRetur,
      totalYardRetur: totalYardRetur,
      totalHPPRetur: totalHPPRetur,
      penjualanBersih: penjualanBersih,
      biayaPokokKain: biayaPokokKain,
      biayaEkspedisiHPP: biayaEkspedisiHPP,
      totalHPP: totalHPPFinal,
      labaKotor: labaKotor,
      bebanOperasionalMap: bebanOperasionalMap,
      totalBebanOperasional: totalBebanOperasional,
      labaBersihOperasional: labaBersihOperasional,
      totalYardJual: totalYardJual,
      yardTerjualBersih: yardTerjualBersih,
      totalPcsJual: totalPcsJual,
      rincianBarangJual: rincianBarangJual
    };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

// ==========================================
// 16. FUNGSI PAYROLL (PENGGAJIAN)
// ==========================================
function getPayrollData(actor, role) {
  try {
    var sheet = _getOrCreateSheet("Payroll", [
      "ID Payroll", "Tanggal Gajian", "Nama Karyawan", "Periode Mulai", "Periode Selesai",
      "Gaji Pokok", "Hari Kerja", "Kehadiran", "Tidak Hadir", 
      "Potongan Absen", "Deduction", "Take Home Pay", "Status", "Catatan"
    ]);
    var data = sheet.getDataRange().getDisplayValues();
    data.shift();

    if (String(role).toLowerCase() !== "admin") {
      // Role user biasa: Hanya tampilkan payroll miliknya sendiri DAN yang statusnya "Terkirim"
      return data.filter(function(row) {
        return row[2] === actor && (row[12] || "").trim() === "Terkirim";
      });
    }
    return data;
  } catch (err) {
    Logger.log("Error getPayrollData: " + err.message);
    return [];
  }
}

function hitungAbsensiKaryawan(namaKaryawan, tglMulai, tglSelesai) {
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Absensi");
    if (!sheet) return { hadir: 0, tidakHadir: 24, totalHariKerja: 24 };

    var data = sheet.getDataRange().getDisplayValues();
    var tanggalHadirSet = {}; // Menghindari duplikasi presensi di hari yang sama

    for (var i = 1; i < data.length; i++) {
      var tglStr = data[i][0];
      var nama = data[i][1];
      var status = data[i][3];

      if (nama === namaKaryawan && tglStr >= tglMulai && tglStr <= tglSelesai) {
        if (status === "Hadir") {
          // Cek apakah tanggal tersebut hari Minggu
          var parts = tglStr.split("-");
          if (parts.length === 3) {
            var d = new Date(parseInt(parts[0]), parseInt(parts[1]) - 1, parseInt(parts[2]));
            // 0 = Minggu (Exclude hari Minggu dari hari kerja efektif)
            if (d.getDay() !== 0) {
              tanggalHadirSet[tglStr] = true;
            }
          }
        }
      }
    }

    var totalHadir = Object.keys(tanggalHadirSet).length;
    // Maksimal kehadiran wajib adalah 24 hari
    var hadirEfektif = Math.min(24, totalHadir);
    var tidakHadir = Math.max(0, 24 - hadirEfektif);

    return { 
      hadir: hadirEfektif, 
      tidakHadir: tidakHadir,
      totalHariKerja: 24
    };
  } catch (err) {
    return { hadir: 0, tidakHadir: 24, totalHariKerja: 24 };
  }
}

function kirimPayroll(payloadJSON, actor, role) {
  try {
    if (String(role).toLowerCase() !== "admin") {
      return { success: false, message: "Akses ditolak! Hanya Admin yang berwenang memproses Payroll." };
    }

    var p = JSON.parse(payloadJSON);
    var sheet = _getOrCreateSheet("Payroll", [
      "ID Payroll", "Tanggal Gajian", "Nama Karyawan", "Periode Mulai", "Periode Selesai",
      "Gaji Pokok", "Hari Kerja", "Kehadiran", "Tidak Hadir", 
      "Potongan Absen", "Deduction", "Take Home Pay", "Status", "Catatan", "Bonus"
    ]);

    var idPayroll = "PR-" + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyyMMdd-HHmmss");
    var totalDeductionNominal = Number(p.deduction) || 0;
    var detailDeductionStr = typeof p.deductionsList === 'object' ? JSON.stringify(p.deductionsList) : (p.catatan || "-");
    var bonusNominal = Number(p.bonus) || 0;
    var statusPayroll = p.status || "Pending";

    sheet.appendRow([
      idPayroll,
      p.tanggalGajian,
      p.namaKaryawan,
      p.periodeMulai,
      p.periodeSelesai,
      p.gajiPokok,
      24,
      p.kehadiran,
      p.tidakHadir,
      p.potonganAbsen,
      totalDeductionNominal,
      p.thp,
      statusPayroll,
      detailDeductionStr,
      bonusNominal
    ]);

    // Sinkronisasi otomatis (hanya masuk jika statusPayroll === "Terkirim")
    _syncPayrollKeKasbon(idPayroll, p.tanggalGajian, p.namaKaryawan, p.deductionsList, statusPayroll);

    catatHistory(actor, role, `Proses Payroll: ${p.namaKaryawan} | Status: ${statusPayroll} | THP: Rp ${Number(p.thp).toLocaleString("id-ID")}`);
    SpreadsheetApp.flush();

    var pesanSukses = (statusPayroll === "Pending") 
      ? "Payroll berhasil dibuat dengan status Pending" 
      : "Payroll berhasil dikirim ke karyawan!";

    return { success: true, message: pesanSukses };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function editPayroll(rowIndex, payloadJSON, actor, role) {
  try {
    if (String(role).toLowerCase() !== "admin") {
      return { success: false, message: "Akses ditolak! Hanya Admin yang berwenang mengedit Payroll." };
    }

    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Payroll");
    if (!sheet) return { success: false, message: "Sheet Payroll tidak ditemukan!" };

    var rowNumber = parseInt(rowIndex) + 2;
    var p = JSON.parse(payloadJSON);
    var oldId = sheet.getRange(rowNumber, 1).getValue();

    var totalDeductionNominal = Number(p.deduction) || 0;
    var detailDeductionStr = typeof p.deductionsList === 'object' ? JSON.stringify(p.deductionsList) : (p.catatan || "-");
    var bonusNominal = Number(p.bonus) || 0;
    var statusPayroll = p.status || "Pending";

    sheet.getRange(rowNumber, 2, 1, 14).setValues([[
      p.tanggalGajian,
      p.namaKaryawan,
      p.periodeMulai,
      p.periodeSelesai,
      p.gajiPokok,
      24,
      p.kehadiran,
      p.tidakHadir,
      p.potonganAbsen,
      totalDeductionNominal,
      p.thp,
      statusPayroll,
      detailDeductionStr,
      bonusNominal
    ]]);

    // Perbarui entri sinkronisasi (hanya masuk jika statusPayroll === "Terkirim")
    _syncPayrollKeKasbon(oldId, p.tanggalGajian, p.namaKaryawan, p.deductionsList, statusPayroll);

    catatHistory(actor, role, `Mengedit Payroll: [${oldId}] ${p.namaKaryawan} | Status: ${statusPayroll} | THP: Rp ${Number(p.thp).toLocaleString("id-ID")}`);
    SpreadsheetApp.flush();

    var pesanSukses = (statusPayroll === "Pending") 
      ? "Payroll berhasil diperbarui dengan status Pending" 
      : "Data payroll berhasil diperbarui dan dikirim ke karyawan!";

    return { success: true, message: pesanSukses };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function hapusPayroll(rowIndex, actor, role) {
  try {
    if (String(role).toLowerCase() !== "admin") {
      return { success: false, message: "Akses ditolak! Hanya Admin yang berwenang menghapus Payroll." };
    }

    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Payroll");
    if (!sheet) return { success: false, message: "Sheet Payroll tidak ditemukan!" };

    var rowNumber = parseInt(rowIndex) + 2;
    var idPayroll = sheet.getRange(rowNumber, 1).getValue();
    var namaKaryawan = sheet.getRange(rowNumber, 3).getValue();

    // Hapus transaksi kasbon yang terikat pada payroll ini
    _hapusKasbonTerkaitPayroll(idPayroll);

    sheet.deleteRow(rowNumber);
    catatHistory(actor, role, `Menghapus Slip Gaji: [${idPayroll}] Karyawan: ${namaKaryawan}`);
    SpreadsheetApp.flush();
    return { success: true, message: "Slip gaji berhasil dihapus!" };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function getAnalisisPiutangDashboard() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("NotaPenjualan");
  if (!sheet) return { success: false, message: "Sheet NotaPenjualan tidak ditemukan." };

  var data = sheet.getDataRange().getDisplayValues();
  if (data.length <= 1) {
    return {
      success: true,
      totalPiutang: 0,
      totalLewatTempo: 0,
      totalTitip: 0,
      totalNota: 0,
      aging: { 
        lancar: { nominal: 0, count: 0 }, 
        d1_14: { nominal: 0, count: 0 }, 
        d15_30: { nominal: 0, count: 0 }, 
        macet: { nominal: 0, count: 0 } 
      },
      pelangganList: [],
      daftarNota: []
    };
  }

  var today = new Date();
  today.setHours(0, 0, 0, 0);

  var totalPiutang = 0;
  var totalLewatTempo = 0;
  var totalTitip = 0;
  var totalNota = 0;

  var aging = {
    lancar: { nominal: 0, count: 0 },
    d1_14: { nominal: 0, count: 0 },
    d15_30: { nominal: 0, count: 0 },
    macet: { nominal: 0, count: 0 }
  };

  var pelangganMap = {};
  var daftarNota = [];

  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    var noNota = row[0] || "-";
    var tglNota = row[1] || "-";
    var pelanggan = (row[2] || "Tanpa Nama").trim();
    var grandTotalNota = parseFloat(String(row[4] || "0").replace(/[^0-9.-]+/g, "")) || 0;
    var caraBayar = row[5] || "-";
    var status = (row[7] || "Belum Lunas").trim();

    // Hanya ambil nota yang belum lunas
    if (status.toLowerCase() === "lunas") continue;

    var pot = null;
    if (row[8]) {
      try { pot = JSON.parse(row[8]); } catch (e) {}
    }

    var nominalTitip = 0;
    if (status.toLowerCase() === "titip" && pot && pot.nominalTitip) {
      nominalTitip = parseFloat(pot.nominalTitip) || 0;
    }
    totalTitip += nominalTitip;

    var sisaPiutang = Math.max(0, grandTotalNota - nominalTitip);
    totalPiutang += sisaPiutang;
    totalNota++;

    // Hitung Umur Piutang dari Tanggal Jatuh Tempo
    var jatuhTempoStr = (pot && pot.jatuhTempo) ? pot.jatuhTempo : "";
    var hariLewat = 0;
    var statusUmur = "Lancar";

    if (jatuhTempoStr) {
      var jtParts = jatuhTempoStr.split("-");
      if (jtParts.length === 3) {
        var tglJT = new Date(parseInt(jtParts[0]), parseInt(jtParts[1]) - 1, parseInt(jtParts[2]));
        tglJT.setHours(0, 0, 0, 0);
        hariLewat = Math.floor((today - tglJT) / (1000 * 60 * 60 * 24));
      }
    }

    if (hariLewat > 0) {
      totalLewatTempo += sisaPiutang;
      if (hariLewat <= 14) {
        statusUmur = "Lewat " + hariLewat + " Hari";
        aging.d1_14.nominal += sisaPiutang;
        aging.d1_14.count++;
      } else if (hariLewat <= 30) {
        statusUmur = "Lewat " + hariLewat + " Hari";
        aging.d15_30.nominal += sisaPiutang;
        aging.d15_30.count++;
      } else {
        statusUmur = "Macet (" + hariLewat + " Hari)";
        aging.macet.nominal += sisaPiutang;
        aging.macet.count++;
      }
    } else {
      statusUmur = jatuhTempoStr ? ("Lancar (Tempo: " + jatuhTempoStr + ")") : "Lancar";
      aging.lancar.nominal += sisaPiutang;
      aging.lancar.count++;
    }

    // Rekap Agregat per Pelanggan
    if (!pelangganMap[pelanggan]) {
      pelangganMap[pelanggan] = {
        pelanggan: pelanggan,
        jumlahNota: 0,
        totalNilaiNota: 0,
        totalTitip: 0,
        sisaPiutang: 0,
        maxHariLewat: -999,
        statusTertua: statusUmur
      };
    }
    pelangganMap[pelanggan].jumlahNota++;
    pelangganMap[pelanggan].totalNilaiNota += grandTotalNota;
    pelangganMap[pelanggan].totalTitip += nominalTitip;
    pelangganMap[pelanggan].sisaPiutang += sisaPiutang;
    if (hariLewat > pelangganMap[pelanggan].maxHariLewat) {
      pelangganMap[pelanggan].maxHariLewat = hariLewat;
      pelangganMap[pelanggan].statusTertua = statusUmur;
    }

    daftarNota.push({
      noNota: noNota,
      tanggal: tglNota,
      pelanggan: pelanggan,
      caraBayar: caraBayar,
      status: status,
      grandTotal: grandTotalNota,
      nominalTitip: nominalTitip,
      sisaPiutang: sisaPiutang,
      jatuhTempo: jatuhTempoStr,
      hariLewat: hariLewat,
      statusUmur: statusUmur
    });
  }

  var pelangganList = Object.keys(pelangganMap).map(function(k) {
    return pelangganMap[k];
  }).sort(function(a, b) { 
    return b.sisaPiutang - a.sisaPiutang; 
  });

  return {
    success: true,
    totalPiutang: totalPiutang,
    totalLewatTempo: totalLewatTempo,
    totalTitip: totalTitip,
    totalNota: totalNota,
    aging: aging,
    pelangganList: pelangganList,
    daftarNota: daftarNota.sort(function(a, b) { return b.hariLewat - a.hariLewat; })
  };
}

// ==========================================
// SINKRONISASI DEDUCTION PAYROLL KE KASBON
// ==========================================
function _syncPayrollKeKasbon(idPayroll, tanggalGajian, namaKaryawan, deductionsList, statusPayroll) {
  try {
    var sheetKasbon = _getOrCreateSheet("Kasbon", ["Tanggal", "Nama Peminjam", "Jenis", "Nominal", "Keterangan"]);
    var lastRow = sheetKasbon.getLastRow();
    var prefixKet = "Potongan Payroll #" + idPayroll;

    // Bersihkan catatan kasbon lama dari ID Payroll ini (jika ada / saat edit / saat status diubah kembali ke Pending)
    if (lastRow > 1) {
      var listKet = sheetKasbon.getRange(2, 5, lastRow - 1, 1).getValues();
      for (var i = listKet.length - 1; i >= 0; i--) {
        if (String(listKet[i][0] || "").indexOf(prefixKet) === 0) {
          sheetKasbon.deleteRow(i + 2);
        }
      }
    }

    // HANYA MASUK KASBON JIKA STATUS "Terkirim" (Jika "Pending", berhenti di sini)
    if (String(statusPayroll).trim() !== "Terkirim") return;

    if (!deductionsList || !Array.isArray(deductionsList)) return;

    // Filter deduction: mendukung penulisan "Bayar Kasbon", "bayar kasbon", maupun "kasbon"
    deductionsList.forEach(function(d) {
      var catClean = (d.catatan || "").toString().trim().toLowerCase();
      var nom = Number(d.nominal) || 0;
      
      if ((catClean === "bayar kasbon" || catClean === "kasbon") && nom > 0) {
        var ket = prefixKet + " (" + (d.catatan || "Bayar Kasbon") + ")";
        sheetKasbon.appendRow([tanggalGajian, namaKaryawan, "Bayar", nom, ket]);
        catatHistory("Sistem", "-", `Auto-Sync Kasbon: [Bayar] ${namaKaryawan} - Rp ${nom.toLocaleString("id-ID")} via Payroll #${idPayroll}`);
      }
    });
  } catch (err) {
    Logger.log("Gagal sinkron kasbon dari payroll: " + err.message);
  }
}

function _hapusKasbonTerkaitPayroll(idPayroll) {
  try {
    var sheetKasbon = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Kasbon");
    if (!sheetKasbon) return;
    var lastRow = sheetKasbon.getLastRow();
    if (lastRow <= 1) return;

    var prefixKet = "Potongan Payroll #" + idPayroll;
    var listKet = sheetKasbon.getRange(2, 5, lastRow - 1, 1).getValues();
    for (var i = listKet.length - 1; i >= 0; i--) {
      if (String(listKet[i][0] || "").indexOf(prefixKet) === 0) {
        sheetKasbon.deleteRow(i + 2);
      }
    }
  } catch (err) {
    Logger.log("Gagal hapus kasbon terkait payroll: " + err.message);
  }
}

// ==========================================
// KELOLA TARGET PENJUALAN & GROWTH FACTOR
// ==========================================
function getTargetPenjualanBulanIni() {
  try {
    var now = new Date();
    var yyyy = now.getFullYear();
    var mm = now.getMonth(); // 0 = Jan, 10 = Nov, dst.
    
    var blnIniStr = yyyy + "-" + String(mm + 1).padStart(2, "0");
    
    var prevDate = new Date(yyyy, mm - 1, 1);
    var prevBlnStr = prevDate.getFullYear() + "-" + String(prevDate.getMonth() + 1).padStart(2, "0");

    // 1. Ambil Nilai Persentase Growth yang Tersimpan (Default: 10%)
    var growthKey = "TARGET_GROWTH_PCT_" + blnIniStr;
    var savedGrowth = PropertiesService.getScriptProperties().getProperty(growthKey);
    var growthPct = (savedGrowth !== null && savedGrowth !== "") ? parseFloat(savedGrowth) : 10;
    var growthMultiplier = 1 + (growthPct / 100);

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    
    // 2. Hitung Penjualan Riil Bulan Ini & Bulan Lalu
    var sheetJual = ss.getSheetByName("NotaPenjualan");
    var omsetBulanIni = 0;
    var yardBulanIni = 0;
    var omsetBulanLalu = 0;
    var yardBulanLalu = 0;

    if (sheetJual && sheetJual.getLastRow() > 1) {
      var dJual = sheetJual.getDataRange().getDisplayValues();
      for (var i = 1; i < dJual.length; i++) {
        var tgl = (dJual[i][1] || "").trim();
        var gt = Number(String(dJual[i][4] || 0).replace(/[^0-9.-]+/g, "")) || 0;
        
        var yrd = 0;
        try {
          var details = JSON.parse(dJual[i][3] || "[]");
          if (Array.isArray(details)) {
            details.forEach(function(it) { yrd += (parseFloat(it.yard) || 0); });
          }
        } catch(e) {}

        if (tgl.indexOf(blnIniStr) === 0) {
          omsetBulanIni += gt;
          yardBulanIni += yrd;
        } else if (tgl.indexOf(prevBlnStr) === 0) {
          omsetBulanLalu += gt;
          yardBulanLalu += yrd;
        }
      }
    }

    // 3. Hitung Beban Operasional Bulan Lalu (Sebagai pengaman)
    var sheetKas = ss.getSheetByName("Kas");
    var bebanOperasionalBulanLalu = 0;
    if (sheetKas && sheetKas.getLastRow() > 1) {
      var dKas = sheetKas.getDataRange().getDisplayValues();
      for (var k = 1; k < dKas.length; k++) {
        var tglK = (dKas[k][0] || "").trim();
        var jns = (dKas[k][2] || "").trim();
        var kat = (dKas[k].length >= 7 ? dKas[k][3] : "-").trim().toLowerCase();
        var nom = Number(String(dKas[k].length >= 7 ? dKas[k][4] : dKas[k][3]).replace(/[^0-9.-]+/g, "")) || 0;

        if (tglK.indexOf(prevBlnStr) === 0 && jns === "Pengeluaran" && kat !== "prive") {
          bebanOperasionalBulanLalu += nom;
        }
      }
    }

    // 4. Hitung Target Berdasarkan Persentase Inputan
    var targetNominal = 0;
    var targetYard = 0;

    if (omsetBulanLalu > 0) {
      targetNominal = Math.round(omsetBulanLalu * growthMultiplier);
      targetYard = yardBulanLalu > 0 ? Math.round(yardBulanLalu * growthMultiplier) : Math.round(targetNominal / 30000);
    } else if (bebanOperasionalBulanLalu > 0) {
      targetNominal = Math.round(((bebanOperasionalBulanLalu + 15000000) / 0.25) * growthMultiplier);
      targetYard = Math.round(targetNominal / 30000);
    } else {
      targetNominal = Math.round(100000000 * growthMultiplier);
      targetYard = Math.round(3500 * growthMultiplier);
    }

    var persenCapai = targetNominal > 0 ? Math.round((omsetBulanIni / targetNominal) * 100) : 0;
    var sisaTarget = Math.max(0, targetNominal - omsetBulanIni);

    return {
      success: true,
      periodeBulanIni: blnIniStr,
      periodeBulanLalu: prevBlnStr,
      growthPct: growthPct,
      targetNominal: targetNominal,
      targetYard: targetYard,
      omsetBulanIni: omsetBulanIni,
      yardBulanIni: yardBulanIni,
      persenCapai: persenCapai,
      sisaTarget: sisaTarget
    };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

// Fungsi Simpan Persentase Growth Baru
function simpanTargetGrowth(persenInput) {
  try {
    var p = parseFloat(persenInput);
    if (isNaN(p)) p = 10;
    var now = new Date();
    var blnIniStr = now.getFullYear() + "-" + String(now.getMonth() + 1).padStart(2, "0");
    var growthKey = "TARGET_GROWTH_PCT_" + blnIniStr;
    PropertiesService.getScriptProperties().setProperty(growthKey, String(p));
    return { success: true, message: "Target growth berhasil diubah menjadi " + p + "%!" };
  } catch(e) {
    return { success: false, message: e.message };
  }
}

// ============================================================
// MODUL PERIOD LOCK / TUTUP BUKU BULANAN KAS (ADDITIVE)
// ============================================================
function _extractYmKas(val) {
  if (!val) return "";
  if (Object.prototype.toString.call(val) === "[object Date]" && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), "yyyy-MM");
  }
  var s = val.toString().trim();
  if (s.indexOf("-") !== -1) {
    var p = s.split("-");
    if (p.length >= 2) {
      if (p[0].length === 4) return p[0] + "-" + p[1].padStart(2, "0");
      if (p.length === 3 && p[2].length === 4) return p[2] + "-" + p[1].padStart(2, "0");
    }
  }
  if (s.indexOf("/") !== -1) {
    var p2 = s.split("/");
    if (p2.length >= 2) {
      if (p2[0].length === 4) return p2[0] + "-" + p2[1].padStart(2, "0");
      if (p2.length === 3 && p2[2].length === 4) return p2[2] + "-" + p2[1].padStart(2, "0");
    }
  }
  return s.substring(0, 7);
}

function _getLockedKasMap() {
  var raw = PropertiesService.getScriptProperties().getProperty("LOCKED_KAS_PERIODS");
  if (!raw) return {};
  try {
    return JSON.parse(raw) || {};
  } catch (e) {
    return {};
  }
}

function _cekPeriodeKasTerkunci(tglVal) {
  var ym = _extractYmKas(tglVal);
  if (!ym) return { locked: false, ym: "" };
  var map = _getLockedKasMap();
  if (map && map[ym]) {
    return { locked: true, ym: ym, info: map[ym] };
  }
  return { locked: false, ym: ym };
}

function getLockedKasPeriods() {
  var map = _getLockedKasMap();
  var list = [];
  Object.keys(map).forEach(function (ym) {
    list.push({
      ym: ym,
      lockedBy: map[ym].lockedBy || "Admin",
      lockedAt: map[ym].lockedAt || "-"
    });
  });
  list.sort(function (a, b) {
    return b.ym.localeCompare(a.ym);
  });
  return list;
}

function kunciPeriodeKas(ym, actor, role) {
  try {
    if (String(role).toLowerCase() !== "admin") {
      return { success: false, message: "Akses ditolak! Hanya Admin yang berwenang mengunci periode kas." };
    }
    var periode = (ym || "").toString().trim();
    if (!/^\d{4}-\d{2}$/.test(periode)) {
      return { success: false, message: "Format periode bulan tidak valid!" };
    }

    var map = _getLockedKasMap();
    if (map[periode]) {
      return { success: false, message: "Periode Kas " + periode + " sudah dalam status terkunci." };
    }

    var waktuSekarang = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");
    map[periode] = {
      lockedBy: actor || "Admin",
      lockedAt: waktuSekarang
    };

    PropertiesService.getScriptProperties().setProperty("LOCKED_KAS_PERIODS", JSON.stringify(map));
    catatHistory(actor, role, "Mengunci Periode Kas (Tutup Buku): " + periode);
    return { success: true, message: "Periode Kas " + periode + " berhasil dikunci!" };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function bukaKunciPeriodeKas(ym, actor, role) {
  try {
    if (String(role).toLowerCase() !== "admin") {
      return { success: false, message: "Akses ditolak! Hanya Admin yang berwenang membuka kunci kas." };
    }
    var periode = (ym || "").toString().trim();
    var map = _getLockedKasMap();
    if (!map[periode]) {
      return { success: false, message: "Periode Kas " + periode + " tidak sedang terkunci." };
    }

    delete map[periode];
    PropertiesService.getScriptProperties().setProperty("LOCKED_KAS_PERIODS", JSON.stringify(map));
    catatHistory(actor, role, "Membuka Kunci Periode Kas: " + periode);
    return { success: true, message: "Kunci Periode Kas " + periode + " berhasil dibuka!" };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

// --- PROTEKSI WRAPPER UNTUK OPERASI KAS MANUAL ---
var _origTambahKas = tambahKas;
tambahKas = function (tanggal, sumber, jenis, kategori, nominal, keterangan, tujuan, actor, role) {
  var cek = _cekPeriodeKasTerkunci(tanggal);
  if (cek.locked) {
    return {
      success: false,
      message: "Periode Kas " + cek.ym + " sudah dikunci (Tutup Buku). Buka kunci terlebih dahulu untuk menambah transaksi pada bulan tersebut."
    };
  }
  return _origTambahKas.apply(this, arguments);
};

var _origEditKas = editKas;
editKas = function (rowIndex, tanggal, sumber, jenis, kategori, nominal, keterangan, tujuan, actor, role) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Kas");
  if (sheet) {
    var rowNumber = parseInt(rowIndex) + 2;
    if (rowNumber >= 2 && rowNumber <= sheet.getLastRow()) {
      var tglLama = sheet.getRange(rowNumber, 1).getDisplayValue();
      var cekLama = _cekPeriodeKasTerkunci(tglLama);
      if (cekLama.locked) {
        return {
          success: false,
          message: "Transaksi ini berada pada Periode Kas " + cekLama.ym + " yang sudah dikunci dan tidak dapat diubah."
        };
      }
    }
  }
  var cekBaru = _cekPeriodeKasTerkunci(tanggal);
  if (cekBaru.locked) {
    return {
      success: false,
      message: "Tanggal tujuan berada pada Periode Kas " + cekBaru.ym + " yang sudah dikunci."
    };
  }
  return _origEditKas.apply(this, arguments);
};

var _origHapusKas = hapusKas;
hapusKas = function (rowIndex, actor, role) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Kas");
  if (sheet) {
    var rowNumber = parseInt(rowIndex) + 2;
    if (rowNumber >= 2 && rowNumber <= sheet.getLastRow()) {
      var tglLama = sheet.getRange(rowNumber, 1).getDisplayValue();
      var cekLama = _cekPeriodeKasTerkunci(tglLama);
      if (cekLama.locked) {
        return {
          success: false,
          message: "Transaksi pada Periode Kas " + cekLama.ym + " sudah dikunci dan tidak dapat dihapus."
        };
      }
    }
  }
  return _origHapusKas.apply(this, arguments);
};

// --- PROTEKSI WRAPPER UNTUK SINKRONISASI NOTA KE KAS ---
function _cekKasNotaTerkunci(prefixKet, tanggalBaru) {
  var cekBaru = _cekPeriodeKasTerkunci(tanggalBaru);
  if (cekBaru.locked) return cekBaru;

  var sheetKas = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Kas");
  if (sheetKas && sheetKas.getLastRow() > 1) {
    var rows = sheetKas.getRange(2, 1, sheetKas.getLastRow() - 1, 6).getDisplayValues();
    for (var i = 0; i < rows.length; i++) {
      if (String(rows[i][5] || "").indexOf(prefixKet) === 0) {
        var cekExisting = _cekPeriodeKasTerkunci(rows[i][0]);
        if (cekExisting.locked) return cekExisting;
      }
    }
  }
  return { locked: false, ym: "" };
}

var _origTambahNotaPenjualan = tambahNotaPenjualan;
tambahNotaPenjualan = function (noNota, tanggal, pelanggan, carabayar, detailJSON, grandTotal, catatan, statusNota, potonganJSON, actor, role) {
  var st = String(statusNota || "").trim().toLowerCase();
  if (st === "lunas" || st === "titip") {
    var extra = {};
    try { if (potonganJSON) extra = JSON.parse(potonganJSON); } catch (e) {}
    var tglKas = (extra.tanggalLunas && String(extra.tanggalLunas).trim() !== "") ? extra.tanggalLunas : tanggal;
    var cek = _cekPeriodeKasTerkunci(tglKas);
    if (cek.locked) {
      return {
        success: false,
        message: "Gagal menyimpan Nota! Periode Kas " + cek.ym + " sudah dikunci (Tutup Buku). Ubah tanggal pelunasan atau buka kunci periode Kas."
      };
    }
  }
  return _origTambahNotaPenjualan.apply(this, arguments);
};

var _origEditNotaPenjualan = editNotaPenjualan;
editNotaPenjualan = function (rowIndex, noNota, tanggal, pelanggan, caraBayar, detailJSON, totalHarga, catatan, statusNota, potonganJSON, actor, role) {
  var extra = {};
  try { if (potonganJSON) extra = JSON.parse(potonganJSON); } catch (e) {}
  var tglKas = (extra.tanggalLunas && String(extra.tanggalLunas).trim() !== "") ? extra.tanggalLunas : tanggal;
  var cek = _cekKasNotaTerkunci("Penjualan Nota #" + noNota, tglKas);
  if (cek.locked) {
    return {
      success: false,
      message: "Gagal mengedit Nota! Mutasi Kas terkait berada pada Periode " + cek.ym + " yang sudah dikunci."
    };
  }
  return _origEditNotaPenjualan.apply(this, arguments);
};

var _origHapusNotaPenjualan = hapusNotaPenjualan;
hapusNotaPenjualan = function (rowIndex, actor, role) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("NotaPenjualan");
  if (sheet) {
    var rowNumber = parseInt(rowIndex) + 2;
    if (rowNumber >= 2 && rowNumber <= sheet.getLastRow()) {
      var noNota = sheet.getRange(rowNumber, 1).getValue();
      var cek = _cekKasNotaTerkunci("Penjualan Nota #" + noNota, "");
      if (cek.locked) return false;
    }
  }
  return _origHapusNotaPenjualan.apply(this, arguments);
};

var _origSyncNotaPenjualanKeKas = syncNotaPenjualanKeKas;
syncNotaPenjualanKeKas = function (noNota, tanggal, caraBayar, nominal, pelanggan, status, potonganJSON) {
  var extra = {};
  try { if (potonganJSON) extra = JSON.parse(potonganJSON); } catch (e) {}
  var tglKas = (extra.tanggalLunas && String(extra.tanggalLunas).trim() !== "") ? extra.tanggalLunas : tanggal;
  var cek = _cekKasNotaTerkunci("Penjualan Nota #" + noNota, tglKas);
  if (cek.locked) return;
  return _origSyncNotaPenjualanKeKas.apply(this, arguments);
};

var _origHapusKasTerkaitNota = hapusKasTerkaitNota;
hapusKasTerkaitNota = function (noNota) {
  var cek = _cekKasNotaTerkunci("Penjualan Nota #" + noNota, "");
  if (cek.locked) return;
  return _origHapusKasTerkaitNota.apply(this, arguments);
};

var _origSyncNotaPembelianKeKas = syncNotaPembelianKeKas;
syncNotaPembelianKeKas = function (noNota, tanggal, sumberKas, nominal, supplier, status, tanggalLunas) {
  var tglKas = (tanggalLunas && String(tanggalLunas).trim() !== "") ? tanggalLunas : tanggal;
  var cek = _cekKasNotaTerkunci("Pembelian Nota #" + noNota, tglKas);
  if (cek.locked) return;
  return _origSyncNotaPembelianKeKas.apply(this, arguments);
};

var _origHapusKasTerkaitNotaBeli = hapusKasTerkaitNotaBeli;
hapusKasTerkaitNotaBeli = function (noNota) {
  var cek = _cekKasNotaTerkunci("Pembelian Nota #" + noNota, "");
  if (cek.locked) return;
  return _origHapusKasTerkaitNotaBeli.apply(this, arguments);
};

// ============================================================
// ANALITIK TAMBAHAN DASHBOARD: TREN MARGIN, LABA BERSIH & PROYEKSI ARUS KAS
// ============================================================
function _parseTglDashboardExtra(val) {
  if (!val) return null;
  if (Object.prototype.toString.call(val) === "[object Date]" && !isNaN(val.getTime())) {
    return new Date(val.getFullYear(), val.getMonth(), val.getDate());
  }
  var s = val.toString().trim();
  if (s.indexOf("-") !== -1) {
    var p = s.split("-");
    if (p.length === 3) {
      if (p[0].length === 4) return new Date(parseInt(p[0], 10), parseInt(p[1], 10) - 1, parseInt(p[2], 10));
      if (p[2].length === 4) return new Date(parseInt(p[2], 10), parseInt(p[1], 10) - 1, parseInt(p[0], 10));
    }
  }
  if (s.indexOf("/") !== -1) {
    var p2 = s.split("/");
    if (p2.length === 3) {
      if (p2[0].length === 4) return new Date(parseInt(p2[0], 10), parseInt(p2[1], 10) - 1, parseInt(p2[2], 10));
      if (p2[2].length === 4) return new Date(parseInt(p2[2], 10), parseInt(p2[1], 10) - 1, parseInt(p2[0], 10));
    }
  }
  var d = new Date(s);
  return isNaN(d.getTime()) ? null : new Date(d.getFullYear(), d.getMonth(), d.getDate());
}

function getDashboardMarginDanProyeksi(tahunStr, mode, bulanPilihan) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetJual = ss.getSheetByName("NotaPenjualan");
    var sheetBeli = ss.getSheetByName("NotaPembelian");
    var sheetBarang = ss.getSheetByName("Barang");
    var sheetRetur = ss.getSheetByName("Retur");
    var sheetKas = ss.getSheetByName("Kas");

    var now = new Date();
    var today = new Date(now.getFullYear(), now.getMonth(), now.getDate());
    var tahun = parseInt(tahunStr, 10) || now.getFullYear();
    var bulanIdx = parseInt(bulanPilihan, 10);
    if (isNaN(bulanIdx)) bulanIdx = now.getMonth();

    var allBulanLabels = ["Jan", "Feb", "Mar", "Apr", "Mei", "Jun", "Jul", "Agu", "Sep", "Okt", "Nov", "Des"];
    var labels = [];
    var totalSlots = 0;

    if (mode === "bulanan") {
      var jumlahHari = new Date(tahun, bulanIdx + 1, 0).getDate();
      totalSlots = jumlahHari;
      for (var h = 1; h <= jumlahHari; h++) labels.push(String(h));
    } else if (mode === "ytd") {
      var maxIndex = (tahun === now.getFullYear()) ? now.getMonth() : 11;
      totalSlots = maxIndex + 1;
      labels = allBulanLabels.slice(0, totalSlots);
    } else {
      totalSlots = 12;
      labels = allBulanLabels.slice();
    }

    function getSlotIndex(d) {
      if (!d || d.getFullYear() !== tahun) return -1;
      var m = d.getMonth();
      if (mode === "bulanan") return m === bulanIdx ? (d.getDate() - 1) : -1;
      if (mode === "ytd") return m <= (tahun === now.getFullYear() ? now.getMonth() : 11) ? m : -1;
      return m;
    }

    // 1. Peta HPP Master Barang
    var mapHPP = {};
    if (sheetBarang && sheetBarang.getLastRow() > 1) {
      var dBarang = sheetBarang.getDataRange().getValues();
      for (var b = 1; b < dBarang.length; b++) {
        var nm = (dBarang[b][0] || "").toString().trim();
        mapHPP[nm] = _parseAngkaBackend(dBarang[b][2]);
      }
    }

    var penjualanBrutoSlot = new Array(totalSlots).fill(0);
    var diskonSlot = new Array(totalSlots).fill(0);
    var hppKainSlot = new Array(totalSlots).fill(0);
    var yardJualSlot = new Array(totalSlots).fill(0);
    var returNilaiSlot = new Array(totalSlots).fill(0);
    var returHppSlot = new Array(totalSlots).fill(0);
    var returYardSlot = new Array(totalSlots).fill(0);
    var bebanOpSlot = new Array(totalSlots).fill(0);

    // Buckets Proyeksi Arus Kas: [<= Hari Ini, 1-7 Hari, 8-14 Hari, 15-30 Hari, > 30 Hari]
    var kasMasukBuckets = [0, 0, 0, 0, 0];
    var kasKeluarBuckets = [0, 0, 0, 0, 0];

    function getProyeksiBucket(dueDate, fallbackDate) {
      var target = dueDate || fallbackDate;
      if (!target) return 0;
      var diffDays = Math.floor((target.getTime() - today.getTime()) / (1000 * 60 * 60 * 24));
      if (diffDays <= 0) return 0;
      if (diffDays <= 7) return 1;
      if (diffDays <= 14) return 2;
      if (diffDays <= 30) return 3;
      return 4;
    }

    // 2. Proses Nota Penjualan (Tren Laba & Proyeksi Kas Masuk dari Piutang)
    if (sheetJual && sheetJual.getLastRow() > 1) {
      var dJual = sheetJual.getDataRange().getDisplayValues();
      for (var j = 1; j < dJual.length; j++) {
        var dNota = _parseTglDashboardExtra(dJual[j][1]);
        var grandTotalNota = Number(String(dJual[j][4] || "0").replace(/[^0-9.-]+/g, "")) || 0;
        var statusNota = (dJual[j][7] || "Belum Lunas").toString().trim();
        var pot = null;
        if (dJual[j][8]) {
          try { pot = JSON.parse(dJual[j][8]); } catch (e) {}
        }

        // Akumulasi slot tren Laba Rugi
        var slot = getSlotIndex(dNota);
        if (slot >= 0 && slot < totalSlots) {
          var diskonNota = (pot && pot.totalDiskon) ? (parseFloat(pot.totalDiskon) || 0) : 0;
          diskonSlot[slot] += diskonNota;
          penjualanBrutoSlot[slot] += (grandTotalNota + diskonNota);

          var items = [];
          try { items = JSON.parse(dJual[j][3]); } catch (e) {}
          items.forEach(function (it) {
            var namaItem = (it.nama || "").toString().trim();
            var yd = parseFloat(it.yard) || 0;
            var hppSatuan = mapHPP[namaItem] || 0;
            hppKainSlot[slot] += (yd * hppSatuan);
            yardJualSlot[slot] += yd;
          });
        }

        // Proyeksi Piutang Belum Lunas / Titip
        if (statusNota.toLowerCase() !== "lunas") {
          var nominalTitip = (statusNota.toLowerCase() === "titip" && pot && pot.nominalTitip)
            ? (parseFloat(pot.nominalTitip) || 0)
            : 0;
          var sisaPiutang = Math.max(0, grandTotalNota - nominalTitip);
          if (sisaPiutang > 0) {
            var tglJT = (pot && pot.jatuhTempo) ? _parseTglDashboardExtra(pot.jatuhTempo) : null;
            var bIdx = getProyeksiBucket(tglJT, dNota);
            kasMasukBuckets[bIdx] += sisaPiutang;
          }
        }
      }
    }

    // 3. Proses Retur Pelanggan
    if (sheetRetur && sheetRetur.getLastRow() > 1) {
      var dRetur = sheetRetur.getDataRange().getDisplayValues();
      for (var r = 1; r < dRetur.length; r++) {
        var jenisRetur = (dRetur[r][2] || "").toString().trim();
        if (jenisRetur !== "Retur Pelanggan") continue;

        var dRet = _parseTglDashboardExtra(dRetur[r][1]);
        var slotR = getSlotIndex(dRet);
        if (slotR >= 0 && slotR < totalSlots) {
          var detailsRetur = [];
          try { detailsRetur = JSON.parse(dRetur[r][5]); } catch (e) {}
          detailsRetur.forEach(function (dr) {
            var ydR = parseFloat(dr.yardRetur) || 0;
            var hgR = parseFloat(dr.harga) || 0;
            var diskonR = parseFloat(dr.diskon) || 0;
            var nmR = (dr.nama || "").toString().trim();
            var hppSatuanR = mapHPP[nmR] || 0;

            var nilaiReturNetto = (dr.totalNetto !== undefined && dr.totalNetto !== null)
              ? (parseFloat(dr.totalNetto) || 0)
              : Math.max(0, (ydR * hgR) - diskonR);

            returNilaiSlot[slotR] += nilaiReturNetto;
            returYardSlot[slotR] += ydR;
            returHppSlot[slotR] += (ydR * hppSatuanR);
          });
        }
      }
    }

    // 4. Proses Nota Pembelian (Proyeksi Kas Keluar Utang Supplier)
    if (sheetBeli && sheetBeli.getLastRow() > 1) {
      var dBeli = sheetBeli.getDataRange().getDisplayValues();
      for (var nb = 1; nb < dBeli.length; nb++) {
        var statusBeli = (dBeli[nb][7] || "Belum Lunas").toString().trim();
        if (statusBeli.toLowerCase() !== "lunas") {
          var totalBeli = Number(String(dBeli[nb][4] || "0").replace(/[^0-9.-]+/g, "")) || 0;
          if (totalBeli > 0) {
            var dBeliTgl = _parseTglDashboardExtra(dBeli[nb][1]);
            var dBeliJT = _parseTglDashboardExtra(dBeli[nb][5]);
            var bIdxBeli = getProyeksiBucket(dBeliJT, dBeliTgl);
            kasKeluarBuckets[bIdxBeli] += totalBeli;
          }
        }
      }
    }

    // 5. Proses Kas (Beban Operasional & Saldo Likuid Saat Ini)
    var akunSaldoMap = { BCA_Kristian_T: 0, BRI_Kristian: 0, BCA_Kristian_G: 0, BCA_Handi: 0, Cash: 0 };
    var pengecualianBeban = ["-", "Balancing", "Pembayaran", "Pembayaran Utang Usaha", "Cicilan", "Ekspedisi", "Prive"];

    if (sheetKas && sheetKas.getLastRow() > 1) {
      var dKas = sheetKas.getDataRange().getDisplayValues();
      for (var k = 1; k < dKas.length; k++) {
        var sumber = (dKas[k][1] || "").toString().trim();
        if (sumber === "Koko_Tahapan") sumber = "BCA_Kristian_T";
        if (sumber === "Koko_BRI") sumber = "BRI_Kristian";
        if (sumber === "Koko_Giro") sumber = "BCA_Kristian_G";
        if (sumber === "Handi") sumber = "BCA_Handi";

        var jenisKas = (dKas[k][2] || "").toString().trim();
        var kategoriKas = (dKas[k].length >= 7 ? dKas[k][3] : "Lain-lain") || "Lain-lain";
        var rawNom = dKas[k].length >= 7 ? dKas[k][4] : dKas[k][3];
        var nom = parseFloat(String(rawNom || "0").replace(/[^0-9.-]+/g, "")) || 0;
        var tujuan = (dKas[k].length >= 7 ? dKas[k][6] : dKas[k][5] || "").toString().trim();
        if (tujuan === "Koko_Tahapan") tujuan = "BCA_Kristian_T";
        if (tujuan === "Koko_BRI") tujuan = "BRI_Kristian";
        if (tujuan === "Koko_Giro") tujuan = "BCA_Kristian_G";
        if (tujuan === "Handi") tujuan = "BCA_Handi";

        if (jenisKas === "Pendapatan") {
          if (akunSaldoMap.hasOwnProperty(sumber)) akunSaldoMap[sumber] += nom;
        } else if (jenisKas === "Pengeluaran") {
          if (akunSaldoMap.hasOwnProperty(sumber)) akunSaldoMap[sumber] -= nom;
        } else if (jenisKas === "Transfer") {
          if (akunSaldoMap.hasOwnProperty(sumber)) akunSaldoMap[sumber] -= nom;
          if (akunSaldoMap.hasOwnProperty(tujuan)) akunSaldoMap[tujuan] += nom;
        }

        var dKasTgl = _parseTglDashboardExtra(dKas[k][0]);
        var slotK = getSlotIndex(dKasTgl);
        if (slotK >= 0 && slotK < totalSlots && jenisKas === "Pengeluaran") {
          if (pengecualianBeban.indexOf(kategoriKas) === -1) {
            bebanOpSlot[slotK] += nom;
          }
        }
      }
    }

    var saldoLikuidSaatIni = 0;
    for (var ak in akunSaldoMap) {
      saldoLikuidSaatIni += akunSaldoMap[ak];
    }

    // 6. Kalkulasi Laba Kotor, Laba Bersih, Margin Kotor (%) & Margin Bersih (%)
    var penjualanBersihSlot = [];
    var labaKotorSlot = [];
    var labaBersihSlot = [];
    var marginKotorPctSlot = [];
    var marginBersihPctSlot = [];

    var totalPenjualanBersih = 0;
    var totalLabaKotor = 0;
    var totalLabaBersih = 0;

    for (var i = 0; i < totalSlots; i++) {
      var pBersih = penjualanBrutoSlot[i] - diskonSlot[i] - returNilaiSlot[i];
      var ydBersih = Math.max(0, yardJualSlot[i] - returYardSlot[i]);
      var pokokKain = Math.max(0, hppKainSlot[i] - returHppSlot[i]);
      var ekspedisiHpp = Math.round(ydBersih * 200);
      var totalHpp = pokokKain + ekspedisiHpp;

      var lKotor = pBersih - totalHpp;
      var lBersih = lKotor - bebanOpSlot[i];

      var mKotor = pBersih > 0 ? Math.round((lKotor / pBersih) * 1000) / 10 : 0;
      var mBersih = pBersih > 0 ? Math.round((lBersih / pBersih) * 1000) / 10 : 0;

      penjualanBersihSlot.push(pBersih);
      labaKotorSlot.push(lKotor);
      labaBersihSlot.push(lBersih);
      marginKotorPctSlot.push(mKotor);
      marginBersihPctSlot.push(mBersih);

      totalPenjualanBersih += pBersih;
      totalLabaKotor += lKotor;
      totalLabaBersih += lBersih;
    }

    var rataMarginBersih = totalPenjualanBersih > 0
      ? Math.round((totalLabaBersih / totalPenjualanBersih) * 1000) / 10
      : 0;

    // 7. Kalkulasi Saldo Kumulatif Proyeksi Arus Kas
    var saldoKumulatifBuckets = [];
    var runningSaldo = saldoLikuidSaatIni;
    for (var bIdx = 0; bIdx < 5; bIdx++) {
      runningSaldo = runningSaldo + kasMasukBuckets[bIdx] - kasKeluarBuckets[bIdx];
      saldoKumulatifBuckets.push(runningSaldo);
    }

    var masuk30Hari = kasMasukBuckets[0] + kasMasukBuckets[1] + kasMasukBuckets[2] + kasMasukBuckets[3];
    var keluar30Hari = kasKeluarBuckets[0] + kasKeluarBuckets[1] + kasKeluarBuckets[2] + kasKeluarBuckets[3];
    var proyeksiSaldo30Hari = saldoLikuidSaatIni + masuk30Hari - keluar30Hari;

    return {
      success: true,
      labels: labels,
      penjualanBersihSlot: penjualanBersihSlot,
      labaKotorSlot: labaKotorSlot,
      labaBersihSlot: labaBersihSlot,
      marginKotorPctSlot: marginKotorPctSlot,
      marginBersihPctSlot: marginBersihPctSlot,
      totalLabaKotor: totalLabaKotor,
      totalLabaBersih: totalLabaBersih,
      rataMarginBersih: rataMarginBersih,
      proyeksi: {
        labels: ["Lewat / Hari Ini", "1–7 Hari", "8–14 Hari", "15–30 Hari", "> 30 Hari"],
        kasMasuk: kasMasukBuckets,
        kasKeluar: kasKeluarBuckets,
        saldoKumulatif: saldoKumulatifBuckets,
        saldoLikuidSaatIni: saldoLikuidSaatIni,
        masuk30Hari: masuk30Hari,
        keluar30Hari: keluar30Hari,
        proyeksiSaldo30Hari: proyeksiSaldo30Hari
      }
    };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

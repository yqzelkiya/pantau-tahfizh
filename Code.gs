function doGet() {
  return HtmlService.createTemplateFromFile('Index')
      .evaluate()
      .setTitle('Monitoring Tahfizh PP Darus Salam')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// ================= LOGIKA LOGIN =================
function checkLogin(username, password) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("User_Login");
  var data = sheet.getDataRange().getValues();
  
  username = username.toString().trim().toLowerCase();
  password = password.toString().trim();
  
  var sheetSantri = ss.getSheetByName("Santri");
  var dataSantri = sheetSantri.getDataRange().getValues();
  for (var s = 1; s < dataSantri.length; s++) {
    var dbNis = dataSantri[s][1] ? dataSantri[s][1].toString().trim().toLowerCase() : "";
    if (dbNis === username && dbNis === password && dbNis !== "") {
      return { status: "SUCCESS", role: "Santri", targetId: dataSantri[s][1].toString().trim() };
    }
  }
  
  for (var i = 1; i < data.length; i++) {
    var dbUser = data[i][1] ? data[i][1].toString().trim().toLowerCase() : ""; 
    var dbPass = data[i][2] ? data[i][2].toString().trim() : "";              
    var role = data[i][3] ? data[i][3].toString().trim() : "";                
    
    if (dbUser === username && dbPass === password) {
      return { status: "SUCCESS", role: role, targetId: username };
    }
  }
  return { status: "FAILED" };
}

// ================= AMBIL DAFTAR SANTRI BINAAN USTADZ =================
function getSantriList(targetId, role) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Santri");
  var data = sheet.getDataRange().getValues();
  var list = [];
  var kelompokUstadz = targetId.toString().trim().toLowerCase();
  
  for (var i = 1; i < data.length; i++) {
    var nis = data[i][1] ? String(data[i][1]).trim() : "";       
    var nama = data[i][2] ? data[i][2].toString().trim() : "";     
    var kelompokSantri = data[i][4] ? data[i][4].toString().trim().toLowerCase() : ""; 
    if (kelompokSantri === kelompokUstadz && nis !== "" && nama !== "") {
      list.push({ nis: nis, nama: nama });
    }
  }
  
  list.sort(function(a, b){
    if(a.nama < b.nama) return -1;
    if(a.nama > b.nama) return 1;
    return 0;
  });
  return list;
}

// ================= LOGIKA 114 SURAH =================
function getSurahList() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Surah"); 
  var data = sheet.getDataRange().getValues();
  var listSurah = [];
  
  for (var i = 1; i < data.length; i++) {
    if (data[i][1]) { // Kolom B: Nama Surat
      listSurah.push(data[i][1].toString().trim());
    }
  }
  return listSurah;
}

function deteksiJuzOtomatis(namaSurah, ayat) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Surah");
  var data = sheet.getDataRange().getValues();
  
  var namaInput = namaSurah.toString().toLowerCase().trim();
  var ayatInput = parseInt(ayat) || 1;
  
  for (var i = 1; i < data.length; i++) {
    var namaSurahSheet = String(data[i][1]).toLowerCase().trim(); // Kolom B
    var juzAwal = parseInt(data[i][2]); // Kolom C
    var ayatGanti = parseInt(data[i][5]); // Kolom F
    
    if (namaSurahSheet === namaInput) {
      if (ayatGanti > 0 && ayatInput >= ayatGanti) {
        return juzAwal + 1;
      }
      return juzAwal;
    }
  }
  return "-"; 
}

function simpanSetoran(dataForm) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var jns = dataForm.jenis;
    var isAbsen = (jns === "Sakit" || jns === "Izin" || jns === "Alfa");
    var sAwal = isAbsen ? "-" : (dataForm.suratAwal || "-");
    var sAkhir = isAbsen ? "-" : (dataForm.suratAkhir || "-");
    var aAwal = isAbsen ? "-" : (dataForm.ayatAwal || "-");
    var aAkhir = isAbsen ? "-" : (dataForm.ayatAkhir || "-");
    var kf = isAbsen ? 0 : (parseFloat(dataForm.jumlahKaca) || 0);
    var lancarStatus = isAbsen ? "-" : (dataForm.kelancaran || "Lancar");
    var juzTerdeteksi = isAbsen ? "-" : deteksiJuzOtomatis(sAkhir, aAkhir);
    
    var sheetMaster = ss.getSheetByName("Log_MZT");
    if (sheetMaster) {
      sheetMaster.appendRow([new Date(), dataForm.tanggal, dataForm.nis, dataForm.nama, jns, sAwal, aAwal, sAkhir, aAkhir, kf, dataForm.ustadz, juzTerdeteksi, lancarStatus]);
    }
    
    var ustadzCleanName = dataForm.ustadz.toString().trim().toLowerCase().replace("ust. ", "").replace("ust.", "").replace("ustzh. ", "").replace("ustzh.", "");
    var sheetName = "log_" + ustadzCleanName;
    var sheet = ss.getSheetByName(sheetName);
    
    if (!sheet) {
      sheet = ss.insertSheet(sheetName);
      sheet.appendRow(["Timestamp", "Tanggal", "NIS", "Nama Santri", "Jenis Setoran", "Awal Surat", "Ayat Awal", "Akhir Surat", "Ayat Akhir", "Jumlah Kaca", "Ustadz", "Juz Terdeteksi", "Kelancaran"]);
    }
    
    sheet.appendRow([new Date(), dataForm.tanggal, dataForm.nis, dataForm.nama, jns, sAwal, aAwal, sAkhir, aAkhir, kf, dataForm.ustadz, juzTerdeteksi, lancarStatus]);
    return { status: "SUCCESS" };
  } catch(e) {
    return { status: "ERROR", message: e.toString() };
  }
}

function getUstadzHistory(ustadzName) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ustadzCleanName = ustadzName.toString().trim().toLowerCase().replace("ust. ", "").replace("ust.", "").replace("ustzh. ", "").replace("ustzh.", "");
  var sheetName = "log_" + ustadzCleanName;
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) return [];
  
  var data = sheet.getDataRange().getValues();
  var riwayat = [];
  for (var i = 1; i < data.length; i++) {
    if (data[i][2]) {
      var formatTgl = (data[i][1] instanceof Date) ? Utilities.formatDate(data[i][1], "GMT+7", "dd/MM/yyyy") : data[i][1].toString();
      riwayat.push({
        tanggal: formatTgl, nis: data[i][2], nama: data[i][3], jenis: data[i][4],
        suratAwal: data[i][5], ayatAwal: data[i][6], suratAkhir: data[i][7], ayatAkhir: data[i][8],
        kaca: data[i][9], juz: data[i][11] || "-", kelancaran: data[i][12] || "Lancar"
      });
    }
  }
  return riwayat.reverse(); 
}

function getAllUstadzLogs(ss) {
  var sheets = ss.getSheets();
  var allLogs = [];
  sheets.forEach(function(sh) {
    if (sh.getName().indexOf("log_") === 0) {
      var data = sh.getDataRange().getValues();
      if (data.length > 1) {
        for (var i = 1; i < data.length; i++) {
          if (data[i][2]) allLogs.push(data[i]);
        }
      }
    }
  });
  return allLogs;
}

function normalizeUstadzName(name) {
  if (!name) return "";
  return String(name).toLowerCase().replace(/(ustadzah|ustadz|ustzh|ust)\.?\s*/g, "").replace(/\s+/g, " ").trim();
}

// ================= REKAP KOMPLIT MONITORING ADMIN =================
function getAdminDashboardData() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetSantri = ss.getSheetByName("Santri");
    var todayStr = Utilities.formatDate(new Date(), "GMT+7", "yyyy-MM-dd");
    
    var mapSantri = {};
    var detailSantri = []; 
    var dataSantri = sheetSantri.getDataRange().getValues();
    
    var statsPutra = { populasi: 0, ziyadah: 0, murojaah: 0, tilawah: 0 };
    var statsPutri = { populasi: 0, ziyadah: 0, murojaah: 0, tilawah: 0 };

    for (var i = 1; i < dataSantri.length; i++) {
      var nis = String(dataSantri[i][1]).trim();
      if (nis) {
        var kls = String(dataSantri[i][3] || "Tanpa Kelas");
        var klp = String(dataSantri[i][4] || "");
        var gender = String(dataSantri[i][5] || "").trim().toUpperCase(); 
        
        if (gender === 'L') statsPutra.populasi++;
        else if (gender === 'P') statsPutri.populasi++;

        mapSantri[nis] = { nama: dataSantri[i][2], kelas: kls, kelompok: klp, gender: gender };
        detailSantri.push({ nis: nis, nama: dataSantri[i][2], kelas: kls, kelompok: klp, totalSetoran: 0, gender: gender });
      }
    }

    var dataLog = getAllUstadzLogs(ss);
    var nisSetorHariIni = new Set();
    var ustadzSetorHariIni = new Set(); 
    var tidakHadirToday = [];
    var rawSetoran = []; 
    var statsToday = { total: 0, ziyadah: 0, murojaah: 0, tilawah: 0 };

    dataLog.forEach(row => {
      var tglObj = new Date(row[1]);
      if (isNaN(tglObj)) return; 
      var tglFormat = Utilities.formatDate(tglObj, "GMT+7", "yyyy-MM-dd");
      var nis = String(row[2]).trim();
      var jenis = String(row[4]).trim();
      var ustadzRaw = String(row[10]);
      
      rawSetoran.push({
        tanggal: tglFormat,
        nis: nis,
        jenis: jenis,
        kelas: mapSantri[nis] ? mapSantri[nis].kelas : "Tanpa Kelas",
        kelompok: mapSantri[nis] ? mapSantri[nis].kelompok : "Lainnya"
      });

      if (tglFormat === todayStr) {
        nisSetorHariIni.add(nis);
        ustadzSetorHariIni.add(ustadzRaw.trim().toLowerCase()); 

        if (jenis === "Sakit" || jenis === "Izin" || jenis === "Alfa") {
          tidakHadirToday.push({ nama: mapSantri[nis]?.nama, jenis: jenis, kelompok: mapSantri[nis]?.kelompok, gender: mapSantri[nis]?.gender });
        } else {
          statsToday.total++;
          
          var genderSantri = mapSantri[nis] ? mapSantri[nis].gender : "";
          
          if (jenis.indexOf("Ziyadah") !== -1) {
            statsToday.ziyadah++;
            if (genderSantri === 'L') statsPutra.ziyadah++;
            if (genderSantri === 'P') statsPutri.ziyadah++;
          }
          else if (jenis.indexOf("Murojaah") !== -1) {
            statsToday.murojaah++;
            if (genderSantri === 'L') statsPutra.murojaah++;
            if (genderSantri === 'P') statsPutri.murojaah++;
          }
          else if (jenis.indexOf("Tilawah") !== -1) {
            statsToday.tilawah++;
            if (genderSantri === 'L') statsPutra.tilawah++;
            if (genderSantri === 'P') statsPutri.tilawah++;
          }
        }
      }
    });

    var sheetUser = ss.getSheetByName("User_Login");
    var dataUser = sheetUser.getDataRange().getValues();
    var ustadzBelumInput = [];
    
    for (var i = 1; i < dataUser.length; i++) {
      if (String(dataUser[i][3]).trim() === "Ustadz") {
        var namaUstadz = String(dataUser[i][1]).trim(); 
        var lowerName = namaUstadz.toLowerCase();
        if (!ustadzSetorHariIni.has(lowerName)) {
          // Deteksi gender ustadz dari namanya
          var genderUstadz = (lowerName.indexOf("ustzh") !== -1 || lowerName.indexOf("ustadzah") !== -1) ? 'P' : 'L';
          ustadzBelumInput.push({ nama: namaUstadz, gender: genderUstadz });
        }
      }
    }

    var listBelumSetor = [];
    for (var n in mapSantri) {
      if (!nisSetorHariIni.has(n)) {
        listBelumSetor.push({ nama: mapSantri[n].nama, kelompok: mapSantri[n].kelompok, gender: mapSantri[n].gender });
      }
    }

    return { 
      totalSantri: Object.keys(mapSantri).length, 
      statsToday: statsToday, 
      statsPutra: statsPutra, 
      statsPutri: statsPutri, 
      belumSetor: listBelumSetor, 
      tidakHadirToday: tidakHadirToday, 
      ustadzBelumInput: ustadzBelumInput,
      detailSantri: detailSantri, 
      rawSetoran: rawSetoran      
    };
  } catch (err) { return { error: err.toString() }; }
}

// ================= LOGIKA TRACKING EXISTING BACAAN WALI SANTRI =================
function getWaliSantriData(nisSantri) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetSantri = ss.getSheetByName("Santri");
  var dataSantri = sheetSantri.getDataRange().getValues();
  var profil = null;
  for (var i = 1; i < dataSantri.length; i++) {
    if (String(dataSantri[i][1]).trim() === String(nisSantri).trim()) {
      profil = { nis: dataSantri[i][1], nama: dataSantri[i][2], kelas: dataSantri[i][3] || "Tidak Ada", kelompok: dataSantri[i][4] || "Tidak Ada" }; break;
    }
  }
  
  function getJuzOrder(juzStr) {
    var juz = parseInt(juzStr);
    if (isNaN(juz)) return 0;
    if (juz === 30) return 1;
    if (juz === 29) return 2;
    if (juz >= 1 && juz <= 28) return juz + 2;
    return 0;
  }

  var logs = getAllUstadzLogs(ss);
  var riwayat = [];
  
  var progressTracker = {
    "Ziyadah": { maxIndex: 0, sumKaca: 0, currentJuz: "-" },
    "Murojaah": { maxIndex: 0, sumKaca: 0, currentJuz: "-" },
    "Tilawah": { maxIndex: 0, sumKaca: 0, currentJuz: "-" }
  };
  
  logs.forEach(function(row) {
    if (String(row[2]).trim() === String(nisSantri).trim()) {
      var kf = parseFloat(row[9]) || 0;
      var jenisStr = String(row[4]);
      
      var targetCat = "";
      if (jenisStr.indexOf("Ziyadah") !== -1) targetCat = "Ziyadah";
      else if (jenisStr.indexOf("Murojaah") !== -1) targetCat = "Murojaah";
      else if (jenisStr.indexOf("Tilawah") !== -1) targetCat = "Tilawah";
      
      if (targetCat !== "") {
        var juzVal = row[11];
        var seqIndex = getJuzOrder(juzVal);
        
        if (seqIndex > 0) {
          if (seqIndex > progressTracker[targetCat].maxIndex) {
            progressTracker[targetCat].maxIndex = seqIndex;
            progressTracker[targetCat].currentJuz = juzVal;
            progressTracker[targetCat].sumKaca = kf;
          } else if (seqIndex === progressTracker[targetCat].maxIndex) {
            progressTracker[targetCat].sumKaca += kf;
          }
        }
      }
      
      var formatTgl = (row[1] instanceof Date) ? Utilities.formatDate(row[1], "GMT+7", "dd/MM/yyyy") : row[1].toString();
      riwayat.push({ tanggal: formatTgl, jenis: row[4], awalSurat: row[5], ayatAwal: row[6], akhirSurat: row[7], ayatAkhir: row[8], kaca: row[9], ustadz: row[10], juz: row[11] || "-" });
    }
  });
  
  riwayat.reverse();
  
  function calcProgress(catObj) {
    if (catObj.maxIndex === 0) return { score: 0, persen: 0 };
    var fraction = Math.min(catObj.sumKaca / 20, 1.0); 
    var score = (catObj.maxIndex - 1) + fraction; 
    var persen = Math.min((score / 30) * 100, 100);
    return { score: score, persen: persen };
  }
  
  var pZiyadah = calcProgress(progressTracker["Ziyadah"]);
  var pMurojaah = calcProgress(progressTracker["Murojaah"]);
  var pTilawah = calcProgress(progressTracker["Tilawah"]);
  
  return { 
    profil: profil, 
    riwayat: riwayat, 
    stats: { 
      juzZiyadah: parseFloat(pZiyadah.score.toFixed(2)),
      juzMurojaah: parseFloat(pMurojaah.score.toFixed(2)),
      juzTilawah: parseFloat(pTilawah.score.toFixed(2)),
      persenZiyadah: parseFloat(pZiyadah.persen.toFixed(2)), 
      persenMurojaah: parseFloat(pMurojaah.persen.toFixed(2)), 
      persenTilawah: parseFloat(pTilawah.persen.toFixed(2)),
      infoZiyadah: progressTracker["Ziyadah"].currentJuz,
      infoMurojaah: progressTracker["Murojaah"].currentJuz,
      infoTilawah: progressTracker["Tilawah"].currentJuz
    } 
  };
}

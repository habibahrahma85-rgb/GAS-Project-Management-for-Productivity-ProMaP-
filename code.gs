// ======================== KONFIGURASI EMAIL & USER ========================
const SUPER_ADMIN_EMAIL = "sobat.umkmpro@gmail.com";
const ADMIN_EMAIL = "habibahrahma85@gmail.com";
// MAP USER - Akan diisi dari sheet MasterPerson secara dinamis
let MAP_USER = {};
// Nama Sheet
const SHEET_PROJECT = "Project Management";
const SHEET_MASTER_PERSON = "MasterPerson";
const SHEET_MASTER_DIVISION = "MasterDivision";
const SHEET_MASTER_PROJECT = "MasterProject";
const SHEET_HOLIDAYS = "MasterHolidays";

// ======================== CACHE SERVER ========================
var PROJECT_DATA_CACHE = null;
var CACHE_TIMESTAMP = 0;
var CACHE_TTL = 30000; // 30 detik

function invalidateDataCache() {
  PROJECT_DATA_CACHE = null;
  CACHE_TIMESTAMP = 0;
  Logger.log("Cache di-reset");
  return "Cache berhasil di-reset";
}

// ======================== FUNGSI PERBAIKI SUPER ADMIN ========================
function perbaikiRoleSuperAdmin() {
  try {
    var profil = dapatkanProfilUser();
    if (profil.role !== "Super Admin") {
      return "❌ Akses Ditolak! Hanya Super Admin yang bisa menjalankan fungsi ini.";
    }
    
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_MASTER_PERSON);
    if (!sheet) return "Sheet MasterPerson tidak ditemukan!";
    
    var data = sheet.getDataRange().getValues();
    var found = false;
    
    for (var i = 1; i < data.length; i++) {
      var email = data[i][1] ? data[i][1].toString().trim().toLowerCase() : "";
      if (email === SUPER_ADMIN_EMAIL.toLowerCase()) {
        sheet.getRange(i + 1, 3).setValue("Super Admin");
        found = true;
        break;
      }
    }
    
    if (!found) {
      sheet.appendRow(["Super Admin", SUPER_ADMIN_EMAIL, "Super Admin"]);
      found = true;
    }
    
    SpreadsheetApp.flush();
    loadMapUserFromSheet(true);
    invalidateDataCache();
    
    return "✅ Role Super Admin berhasil diperbaiki untuk " + SUPER_ADMIN_EMAIL;
  } catch(e) {
    return "Error: " + e.toString();
  }
}

// Fungsi untuk menghitung hari kerja (Sabtu dihitung, Minggu/Merah tidak)
function hitungHariKerja(startDate, endDate) {
  try {
    var start = new Date(startDate);
    var end = new Date(endDate);
    if (isNaN(start.getTime()) || isNaN(end.getTime())) return 0;
    if (start > end) return 0;
    
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var liburSheet = ss.getSheetByName(SHEET_HOLIDAYS);
    var liburData = liburSheet ? liburSheet.getDataRange().getValues() : [];
    var daftarLibur = [];
    for (var i = 0; i < liburData.length; i++) {
      if (liburData[i][0]) {
        var d = new Date(liburData[i][0]);
        if (!isNaN(d.getTime())) {
          daftarLibur.push(d.setHours(0,0,0,0));
        }
      }
    }
    
    var count = 0;
    var curDate = new Date(start);
    var endTime = new Date(end).setHours(0,0,0,0);
    
    while (curDate <= end) {
      var day = curDate.getDay();
      var time = new Date(curDate).setHours(0,0,0,0);
      if (day !== 0 && daftarLibur.indexOf(time) === -1) {
        count++;
      }
      curDate.setDate(curDate.getDate() + 1);
    }
    return count;
  } catch(e) {
    Logger.log("Error hitungHariKerja: " + e.toString());
    return 0;
  }
}

function onOpen() {
  MAP_USER = loadMapUserFromSheet();
}

// Sinkronisasi Libur dari Kalender Publik Google
function sinkronisasiLiburNasional() {
  try {
    var calId = "en.indonesian#holiday@group.v.calendar.google.com";
    var cal = CalendarApp.getCalendarById(calId);
    if (!cal) return "Gagal mengakses kalender publik Indonesia";
    
    var now = new Date();
    var startDate = new Date(now.getFullYear() - 1, 0, 1);
    var endDate = new Date(now.getFullYear() + 2, 0, 1);
    var events = cal.getEvents(startDate, endDate);
    
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_HOLIDAYS) || ss.insertSheet(SHEET_HOLIDAYS);
    sheet.clear();
    
    var data = [];
    for (var i = 0; i < events.length; i++) {
      var ev = events[i];
      var evStart = ev.getStartTime();
      if (evStart) {
        data.push([evStart]);
      }
    }
    
    if (data.length > 0) {
      sheet.getRange(1, 1, data.length, 1).setValues(data);
    }
    
    return "✅ Sinkronisasi Libur Selesai! " + data.length + " hari libur ditemukan.";
  } catch(e) {
    return "Error sinkronisasi: " + e.toString();
  }
}

// ======================== FUNGSI INISIALISASI ========================
function initMasterPersonSheet() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_MASTER_PERSON);
    if (!sheet) {
      sheet = ss.insertSheet(SHEET_MASTER_PERSON);
      sheet.getRange(1, 1, 1, 3).setValues([["Nama", "Email", "Role"]]);
      
      var defaultUsers = [
        ["Arfin M", "sobat.umkmpro@gmail.com", "Super Admin"],
        ["Habibah", "habibahrahma85@gmail.com", "Admin"],
        ["Naufal", "naufaleurasia@gmail.com", "PIC"],
        ["Nurida", "nuridayt@gmail.com", "PIC"],
        ["Tes STAFF/PIC", "arah.hara.89@gmail.com", "PIC"]
      ];
      if (defaultUsers.length > 0) {
        sheet.getRange(2, 1, defaultUsers.length, 3).setValues(defaultUsers);
      }
    }
    
    var header = sheet.getRange(1, 1, 1, 3).getValues()[0];
    if (header[0] !== "Nama" || header[1] !== "Email" || header[2] !== "Role") {
      sheet.getRange(1, 1, 1, 3).setValues([["Nama", "Email", "Role"]]);
    }
    
    return sheet;
  } catch(e) {
    Logger.log("Error initMasterPersonSheet: " + e.toString());
    return null;
  }
}

function loadMapUserFromSheet(forceRefresh = false) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_MASTER_PERSON);
    if (!sheet) {
      sheet = initMasterPersonSheet();
    }
    if (!sheet) return {};
    
    var data = sheet.getDataRange().getValues();
    var tempMap = {};
    for (var i = 1; i < data.length; i++) {
      var nama = data[i][0] ? data[i][0].toString().trim() : "";
      var email = data[i][1] ? data[i][1].toString().trim() : "";
      var role = data[i][2] ? data[i][2].toString().trim() : "PIC";
      
      if (email && email !== "") {
        tempMap[email.toLowerCase()] = { 
          nama: nama || email.split('@')[0], 
          role: role,
          rowIndex: i + 1
        };
      }
    }
    
    MAP_USER = tempMap;
    Logger.log("MAP_USER loaded: " + Object.keys(MAP_USER).length + " users");
    return MAP_USER;
  } catch(e) {
    Logger.log("Error loadMapUserFromSheet: " + e.toString());
    return {};
  }
}

// ======================== DO GET ========================
function doGet() {
  loadMapUserFromSheet(true);
  return HtmlService.createHtmlOutputFromFile('index')
      .setTitle('Project Manager - Sobat UMKM Pro')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1.0, maximum-scale=1.0');
}

// ======================== FUNGSI AUTENTIKASI ========================
function dapatkanProfilUser() {
  loadMapUserFromSheet(true);
  
  var emailUser = "";
  try {
    emailUser = Session.getActiveUser().getEmail();
  } catch (e) {
    Logger.log("Gagal memuat Active User Session: " + e.toString());
  }
  
  if (!emailUser || emailUser === "") {
    try {
      emailUser = PropertiesService.getUserProperties().getProperty('userEmail');
    } catch(e) {}
  }
  
  if (!emailUser || emailUser === "") {
    return {
      email: "TIDAK_TERDETEKSI",
      namaPIC: "User Belum Login",
      role: "Tidak Terautentikasi",
      error: "Silakan login ke akun Google Anda terlebih dahulu"
    };
  }
  
  emailUser = emailUser.trim().toLowerCase();
  
  var userData = MAP_USER[emailUser];
  
  if (!userData) {
    return {
      email: emailUser,
      namaPIC: "User Tidak Terdaftar",
      role: "Tidak Punya Akses",
      error: "Email Anda belum terdaftar. Hubungi Administrator."
    };
  }
  
  return {
    email: emailUser,
    namaPIC: userData.nama,
    role: userData.role || "PIC",
    error: null
  };
}

// ======================== FUNGSI MANAJEMEN USER ========================
function tambahMasterPerson(nama, email, role) {
  var profil = dapatkanProfilUser();
  if (profil.role !== "Super Admin" && profil.role !== "Admin") {
    return "❌ Otoritas Ditolak! Hanya Super Admin dan Admin yang bisa menambah user.";
  }
  
  if (!nama || !email) return "❌ Nama dan Email harus diisi!";
  if (!role) role = "PIC";
  email = email.trim().toLowerCase();
  if (!email.includes('@')) return "❌ Email tidak valid!";
  
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_MASTER_PERSON);
    if (!sheet) {
      sheet = initMasterPersonSheet();
    }
    
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][1] && data[i][1].toString().toLowerCase() === email) {
        return "❌ Email sudah terdaftar!";
      }
    }
    
    sheet.appendRow([nama.trim(), email, role]);
    SpreadsheetApp.flush();
    
    try {
      var fileId = ss.getId();
      DriveApp.getFileById(fileId).addViewer(email);
    } catch(driveErr) {
      Logger.log("Gagal memberikan akses Drive: " + driveErr.toString());
    }
    loadMapUserFromSheet(true);
    
    return "✅ Sukses tambah user " + nama + " dengan role " + role + "!";
  } catch(e) {
    return "Error: " + e.toString();
  }
}

function hapusMasterPerson(rowIndex) {
  var profil = dapatkanProfilUser();
  if (profil.role !== "Super Admin" && profil.role !== "Admin") {
    return "❌ Otoritas Ditolak! Hanya Super Admin dan Admin yang bisa menghapus user.";
  }
  
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_MASTER_PERSON);
    if (!sheet) return "Sheet tidak ditemukan!";
    
    var lastRow = sheet.getLastRow();
    if (rowIndex > lastRow) return "Baris tidak valid!";
    if (rowIndex < 2) return "Tidak bisa menghapus header!";
    
    var emailToDelete = sheet.getRange(rowIndex, 2).getValue();
    if (!emailToDelete) return "Email tidak ditemukan!";
    emailToDelete = emailToDelete.toString().toLowerCase();
    
    var data = sheet.getDataRange().getValues();
    var superAdminCount = 0;
    var isSuperAdmin = false;
    
    for (var i = 1; i < data.length; i++) {
      if (data[i][2] === "Super Admin") {
        superAdminCount++;
        if (data[i][1] && data[i][1].toString().toLowerCase() === emailToDelete) {
          isSuperAdmin = true;
        }
      }
    }
    
    if (emailToDelete === SUPER_ADMIN_EMAIL.toLowerCase()) {
      return "🔒 TIDAK BISA! " + SUPER_ADMIN_EMAIL + " adalah Super Admin utama dan tidak boleh dihapus!";
    }
    
    if (superAdminCount <= 1 && isSuperAdmin) {
      return "Tidak bisa menghapus Super Admin terakhir!";
    }
    
    sheet.deleteRow(rowIndex);
    SpreadsheetApp.flush();
    loadMapUserFromSheet(true);
    
    return "✅ Sukses hapus user " + emailToDelete + "!";
  } catch(e) {
    return "Error: " + e.toString();
  }
}

function updateRoleUser(email, newRole) {
  var profil = dapatkanProfilUser();
  if (profil.role !== "Super Admin") {
    return "❌ Otoritas Ditolak! Hanya Super Admin yang bisa mengubah role user.";
  }
  
  if (!email || !newRole) return "❌ Email dan Role harus diisi!";
  
  email = email.trim().toLowerCase();
  
  if (email === SUPER_ADMIN_EMAIL.toLowerCase() && newRole !== "Super Admin") {
    return "🔒 TIDAK BISA! " + SUPER_ADMIN_EMAIL + " adalah Super Admin utama dan tidak boleh diturunkan rolenya!";
  }
  
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_MASTER_PERSON);
    if (!sheet) return "Sheet tidak ditemukan!";
    
    var data = sheet.getDataRange().getValues();
    var found = false;
    var rowIndex = -1;
    var oldRole = "";
    
    for (var i = 1; i < data.length; i++) {
      if (data[i][1] && data[i][1].toString().toLowerCase() === email) {
        rowIndex = i + 1;
        oldRole = data[i][2] || "";
        
        if (newRole !== "Super Admin") {
          var superAdminCount = 0;
          for (var j = 1; j < data.length; j++) {
            if (data[j][2] === "Super Admin") superAdminCount++;
          }
          if (superAdminCount <= 1 && oldRole === "Super Admin") {
            return "Tidak bisa menurunkan Super Admin terakhir!";
          }
        }
        
        sheet.getRange(rowIndex, 3).setValue(newRole);
        found = true;
        break;
      }
    }
    
    if (!found) return "Email tidak ditemukan!";
    
    SpreadsheetApp.flush();
    loadMapUserFromSheet(true);
    
    return "✅ Sukses update role " + email + " dari " + oldRole + " menjadi " + newRole + "!";
  } catch(e) {
    return "Error: " + e.toString();
  }
}

function updateNamaUser(email, newNama) {
  var profil = dapatkanProfilUser();
  if (profil.role !== "Super Admin" && profil.role !== "Admin") {
    return "❌ Otoritas Ditolak! Hanya Super Admin dan Admin yang bisa mengubah nama user.";
  }
  
  if (!email || !newNama) return "❌ Email dan Nama harus diisi!";
  
  email = email.trim().toLowerCase();
  newNama = newNama.trim();
  
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_MASTER_PERSON);
    if (!sheet) return "Sheet tidak ditemukan!";
    
    var data = sheet.getDataRange().getValues();
    var found = false;
    
    for (var i = 1; i < data.length; i++) {
      if (data[i][1] && data[i][1].toString().toLowerCase() === email) {
        sheet.getRange(i + 1, 1).setValue(newNama);
        found = true;
        break;
      }
    }
    
    if (!found) return "Email tidak ditemukan!";
    
    SpreadsheetApp.flush();
    loadMapUserFromSheet(true);
    
    return "✅ Sukses update nama " + email + " menjadi " + newNama + "!";
  } catch(e) {
    return "Error: " + e.toString();
  }
}

function getMasterPerson() {
  loadMapUserFromSheet(true);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_MASTER_PERSON);
    if (!sheet) {
      sheet = initMasterPersonSheet();
    }
    if (!sheet) return [];
    
    var data = sheet.getDataRange().getValues();
    if (data.length <= 1) return [];
    var result = [];
    
    for (var i = 1; i < data.length; i++) {
      result.push({
        rowIndex: i + 1,
        nama: data[i][0] ? data[i][0].toString() : "",
        email: data[i][1] ? data[i][1].toString() : "",
        role: data[i][2] ? data[i][2].toString() : "PIC"
      });
    }
    return result;
  } catch(e) {
    Logger.log("Error getMasterPerson: " + e.toString());
    return [];
  }
}

// ======================== MASTER DATA LAINNYA ========================
function getMasterDivision() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_MASTER_DIVISION);
    if (!sheet) {
      sheet = ss.insertSheet(SHEET_MASTER_DIVISION);
      sheet.getRange(1, 1, 1, 2).setValues([["ID", "Division"]]);
      var divisionData = [
        [1, "Direktur"], [2, "Manager"], [3, "Marketing"], [4, "Produksi"],
        [5, "Operational"], [6, "HRD"], [7, "Finance"], [8, "HR BP"],
        [9, "Digital Marketing"], [10, "WA Marketing"], [11, "Sales"],
        [12, "Customer Service"], [13, "IT Development"], [14, "Quality Control"],
        [15, "Logistik"], [16, "Procurement"], [17, "Legal"]
      ];
      sheet.getRange(2, 1, divisionData.length, 2).setValues(divisionData);
    }
    var data = sheet.getDataRange().getValues();
    if (data.length <= 1) return [];
    return data.slice(1).map(row => ({ id: row[0], division: row[1] }));
  } catch(e) {
    Logger.log("Error getMasterDivision: " + e.toString());
    return [];
  }
}

function getMasterProject() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_MASTER_PROJECT);
    if (!sheet) {
      sheet = ss.insertSheet(SHEET_MASTER_PROJECT);
      sheet.getRange(1, 1, 1, 2).setValues([["ID", "ProjectGoal"]]);
      var projectData = [
        [1, "LM - Ebook"], [2, "LM - Webinar Bisnis 300 juta pertama"],
        [3, "LM - Tools Guide Wawancara"], [4, "LM - Tools Keuangan UMKM"],
        [5, "TW - Training BMG (Offline)"], [6, "TW - Training IBU (Offline)"],
        [7, "TW - Training BRM (lite version)"], [8, "TW - Webinar BMG (Online)"],
        [9, "TW - Webinar IBU (Online)"], [10, "TW - Webinar Teknik Wawancara SDM"],
        [11, "TW - Tools Tracking Productivity"], [12, "TW - Tools SMART Goals"],
        [13, "CO - Training BMP"], [14, "CO - Training BES"], [15, "CO - Training MBS"],
        [16, "CO - Mentoring 360 Business Review"], [17, "CO - Mentoring Business System Excellent"],
        [18, "CO - Consulting Rekrutmen SDM Pro Player"], [19, "PM - Training IH BMP"],
        [20, "PM - Training IH BES"], [21, "PM - Consulting BFS"],
        [22, "PM - Consulting Membangun SISTIM"], [23, "Con - Mentoring GM"],
        [24, "TW - Webinar SBPC"], [25, "LM - BOS Check"],
        [26, "LM - Website Sobat UMKM Pro"], [27, "LM - Affiliate Sobat UMKM Pro"],
        [28, "Kalender Akademik"], [29, "Trainer"]
      ];
      sheet.getRange(2, 1, projectData.length, 2).setValues(projectData);
    }
    var data = sheet.getDataRange().getValues();
    if (data.length <= 1) return [];
    return data.slice(1).map(row => ({ id: row[0], projectGoal: row[1] }));
  } catch(e) {
    Logger.log("Error getMasterProject: " + e.toString());
    return [];
  }
}

function tambahMasterDivision(division) {
  var profil = dapatkanProfilUser();
  if (profil.role !== "Super Admin" && profil.role !== "Admin") {
    return "Otoritas Ditolak!";
  }
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_MASTER_DIVISION);
    if (!sheet) sheet = ss.insertSheet(SHEET_MASTER_DIVISION);
    var lastRow = sheet.getLastRow();
    var lastId = lastRow > 1 ? sheet.getRange(lastRow, 1).getValue() : 0;
    var newId = lastId + 1;
    sheet.appendRow([newId, division]);
    SpreadsheetApp.flush();
    invalidateDataCache();
    return "Sukses tambah division!";
  } catch(e) {
    return "Error: " + e.toString();
  }
}

function hapusMasterDivision(rowIndex) {
  var profil = dapatkanProfilUser();
  if (profil.role !== "Super Admin" && profil.role !== "Admin") {
    return "Otoritas Ditolak!";
  }
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_MASTER_DIVISION);
    sheet.deleteRow(rowIndex);
    SpreadsheetApp.flush();
    invalidateDataCache();
    return "Sukses hapus division!";
  } catch(e) {
    return "Error: " + e.toString();
  }
}

function tambahMasterProject(projectGoal) {
  var profil = dapatkanProfilUser();
  if (profil.role !== "Super Admin" && profil.role !== "Admin") {
    return "Otoritas Ditolak!";
  }
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_MASTER_PROJECT);
    if (!sheet) sheet = ss.insertSheet(SHEET_MASTER_PROJECT);
    var lastRow = sheet.getLastRow();
    var lastId = lastRow > 1 ? sheet.getRange(lastRow, 1).getValue() : 0;
    var newId = lastId + 1;
    sheet.appendRow([newId, projectGoal]);
    SpreadsheetApp.flush();
    invalidateDataCache();
    return "Sukses tambah project!";
  } catch(e) {
    return "Error: " + e.toString();
  }
}

function hapusMasterProject(rowIndex) {
  var profil = dapatkanProfilUser();
  if (profil.role !== "Super Admin" && profil.role !== "Admin") {
    return "Otoritas Ditolak!";
  }
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_MASTER_PROJECT);
    sheet.deleteRow(rowIndex);
    SpreadsheetApp.flush();
    invalidateDataCache();
    return "Sukses hapus project!";
  } catch(e) {
    return "Error: " + e.toString();
  }
}

// ======================== FUNGSI CALENDAR ========================
function cekDanTambahKolomCalendarId() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_PROJECT);
  if (!sheet) return;
  
  var lastCol = sheet.getLastColumn();
  if (lastCol < 12) {
    sheet.getRange(1, 12).setValue("CalendarEventId");
    var lastRow = sheet.getLastRow();
    
    if (lastRow >= 7) {
      var data = sheet.getRange(7, 1, lastRow - 6, 11).getValues();
      
      for (var i = 0; i < data.length; i++) {
        var row = data[i];
        var picName = row[5];
        var taskTitle = row[1];
        var projectGoal = row[3];
        var startDate = row[7];
        var endDate = row[8];
        
        if (picName && taskTitle && startDate && endDate) {
          var emailTarget = getEmailFromNamaPIC(picName);
          if (emailTarget) {
            var eventId = cariEventIdByTitle(emailTarget, "[" + projectGoal + "] " + taskTitle, new Date(startDate), new Date(endDate));
            if (eventId) {
              sheet.getRange(7 + i, 12).setValue(eventId);
            }
          }
        }
      }
    }
  }
}

function getEmailFromNamaPIC(namaPIC) {
  loadMapUserFromSheet(true);
  for (var email in MAP_USER) {
    if (MAP_USER[email].nama === namaPIC) return email;
  }
  return "";
}

function dapatkanKalenderUser(emailTarget) {
  try {
    var cal = CalendarApp.getCalendarById(emailTarget);
    if (cal) return cal;
  } catch(e) {}
  return CalendarApp.getDefaultCalendar();
}

function cariEventIdByTitle(emailTarget, judul, startDate, endDate) {
  try {
    var cal = dapatkanKalenderUser(emailTarget);
    var events = cal.getEvents(startDate, endDate);
    for (var i = 0; i < events.length; i++) {
      if (events[i].getTitle() === judul) {
        return events[i].getId();
      }
    }
  } catch(e) {}
  return "";
}

function buatEventCalendar(picName, taskTitle, projectGoal, division, outcome, priority, startDateStr, endDateStr) {
  try {
    var emailTarget = getEmailFromNamaPIC(picName);
    if (!emailTarget) return "";
    var cal = dapatkanKalenderUser(emailTarget);
    var start = new Date(startDateStr);
    var end = new Date(endDateStr);
    end.setHours(23, 59, 59, 999);
    
    var judulLengkap = "[" + projectGoal + "] " + taskTitle;
    var deskripsi = "Division: " + division + "\nPIC: " + picName + "\nOutcome: " + outcome + "\nPriority: " + priority;
    var event = cal.createEvent(judulLengkap, start, end, { description: deskripsi });
    return event.getId();
  } catch(e) {
    Logger.log("Gagal buat event: " + e.toString());
    return "";
  }
}

function updateEventCalendar(eventId, picName, taskTitle, projectGoal, division, outcome, priority, startDateStr, endDateStr) {
  try {
    if (!eventId || eventId === "") return false;
    var emailTarget = getEmailFromNamaPIC(picName);
    if (!emailTarget) return false;
    
    var cal = dapatkanKalenderUser(emailTarget);
    var start = new Date(startDateStr);
    var end = new Date(endDateStr);
    end.setHours(23, 59, 59, 999);
    
    var events = cal.getEvents(start, end);
    for (var i = 0; i < events.length; i++) {
      if (events[i].getId() === eventId) {
        var judulBaru = "[" + projectGoal + "] " + taskTitle;
        events[i].setTitle(judulBaru);
        events[i].setDescription("Division: " + division + "\nPIC: " + picName + "\nOutcome: " + outcome + "\nPriority: " + priority);
        events[i].setTime(start, end);
        return true;
      }
    }
    
    var now = new Date();
    var startSearch = new Date(now.getFullYear() - 1, now.getMonth(), now.getDate());
    var endSearch = new Date(now.getFullYear() + 1, now.getMonth(), now.getDate());
    
    events = cal.getEvents(startSearch, endSearch);
    for (var j = 0; j < events.length; j++) {
      if (events[j].getId() === eventId) {
        events[j].setTitle(judulBaru);
        events[j].setDescription("Division: " + division + "\nPIC: " + picName + "\nOutcome: " + outcome + "\nPriority: " + priority);
        events[j].setTime(start, end);
        return true;
      }
    }
    return false;
  } catch(e) {
    Logger.log("Gagal update event: " + e.toString());
    return false;
  }
}

function hapusEventCalendar(eventId, picName, taskTitle, projectGoal, startDate, endDate) {
  try {
    if (!eventId || eventId === "") {
      Logger.log("Tidak ada Event ID - mencoba hapus berdasarkan judul");
      return hapusEventBerdasarkanJudul(picName, taskTitle, projectGoal, startDate, endDate);
    }
    
    var emailTarget = getEmailFromNamaPIC(picName);
    if (!emailTarget) {
      Logger.log("Email target tidak ditemukan");
      return false;
    }
    
    var cal = dapatkanKalenderUser(emailTarget);
    if (!cal) {
      Logger.log("Kalender tidak ditemukan");
      return false;
    }
    
    var now = new Date();
    var startSearch = new Date(now.getFullYear() - 2, now.getMonth(), now.getDate());
    var endSearch = new Date(now.getFullYear() + 2, now.getMonth(), now.getDate());
    
    var events = cal.getEvents(startSearch, endSearch);
    
    for (var i = 0; i < events.length; i++) {
      if (events[i].getId() === eventId) {
        events[i].deleteEvent();
        Logger.log("Event berhasil dihapus dengan ID: " + eventId);
        return true;
      }
    }
    
    Logger.log("Event ID tidak ditemukan: " + eventId);
    return hapusEventBerdasarkanJudul(picName, taskTitle, projectGoal, startDate, endDate);
  } catch(e) {
    Logger.log("Error hapusEventCalendar: " + e.toString());
    return false;
  }
}

function hapusEventBerdasarkanJudul(picName, taskTitle, projectGoal, startDate, endDate) {
  try {
    if (!picName || !taskTitle) return false;
    var emailTarget = getEmailFromNamaPIC(picName);
    if (!emailTarget) return false;
    
    var cal = dapatkanKalenderUser(emailTarget);
    if (!cal) return false;
    
    var start, end;
    if (startDate && endDate) {
      start = new Date(startDate);
      end = new Date(endDate);
      end.setHours(23, 59, 59, 999);
    } else {
      start = new Date();
      start.setMonth(start.getMonth() - 1);
      end = new Date();
      end.setMonth(end.getMonth() + 3);
    }
    
    var events = cal.getEvents(start, end);
    var judulLengkap = "[" + projectGoal + "] " + taskTitle;
    
    for (var i = 0; i < events.length; i++) {
      if (events[i].getTitle() === judulLengkap) {
        events[i].deleteEvent();
        Logger.log("Event berhasil dihapus berdasarkan judul: " + judulLengkap);
        return true;
      }
    }
    
    Logger.log("Event tidak ditemukan dengan judul: " + judulLengkap);
    return false;
  } catch(e) {
    Logger.log("Error hapusEventBerdasarkanJudul: " + e.toString());
    return false;
  }
}

// ======================== AMBIL DATA PROJECT (MAIN FUNCTION) ========================
function ambilDataProject(params) {
  try {
    var profil = dapatkanProfilUser();
    if (profil.error) return { error: profil.error };
    
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_PROJECT);
    if (!sheet) return { error: "Sheet 'Project Management' tidak ditemukan" };
    
    // Cek cache untuk request tanpa filter
    var isNoFilter = !params || (!params.projectGoal && !params.division && !params.pic && !params.startDate && !params.endDate);
    var now = Date.now();
    
    if (isNoFilter && PROJECT_DATA_CACHE && (now - CACHE_TIMESTAMP) < CACHE_TTL) {
      Logger.log("Menggunakan server cache - " + PROJECT_DATA_CACHE.length + " items");
      return PROJECT_DATA_CACHE;
    }
    
    cekDanTambahKolomCalendarId();
    
    var barisTerakhir = sheet.getLastRow();
    if (barisTerakhir < 7) return [];
    
    var dataMentah = sheet.getRange(7, 1, barisTerakhir - 6, 12).getValues();
    var dataFilter = [];
    
    // Parse filter params
    var filterProject = params && params.projectGoal ? params.projectGoal : "";
    var filterDivision = params && params.division ? params.division : "";
    var filterPIC = params && params.pic ? params.pic : "";
    var filterStartDate = params && params.startDate ? params.startDate : "";
    var filterEndDate = params && params.endDate ? params.endDate : "";
    
    for (var i = 0; i < dataMentah.length; i++) {
      var row = dataMentah[i];
      var picData = row[5] ? row[5].toString() : "";
      var emailPemilikData = getEmailFromNamaPIC(picData);
      var includeRow = false;
      
      // === ROLE-BASED FILTERING ===
      if (profil.role === "Super Admin") {
        includeRow = true;
      } else if (profil.role === "Admin") {
        if (emailPemilikData !== SUPER_ADMIN_EMAIL) {
          includeRow = true;
        }
      } else {
        if (picData === profil.namaPIC || picData === "" || !picData) {
          includeRow = true;
        }
      }
      
      // === MULTI-FILTER ===
      if (includeRow) {
        if (filterProject && filterProject !== "") {
          var projectVal = row[3] ? row[3].toString() : "";
          if (projectVal !== filterProject) includeRow = false;
        }
        if (includeRow && filterDivision && filterDivision !== "") {
          var divVal = row[4] ? row[4].toString() : "";
          if (divVal !== filterDivision) includeRow = false;
        }
        if (includeRow && filterPIC && filterPIC !== "") {
          var picVal = row[5] ? row[5].toString() : "";
          if (profil.role !== "PIC") {
            if (picVal !== filterPIC) includeRow = false;
          }
        }
        if (includeRow) {
          var rowStart = row[7] ? new Date(row[7]) : null;
          var rowEnd = row[8] ? new Date(row[8]) : null;
          
          if (filterStartDate && filterStartDate !== "") {
            var filterStart = new Date(filterStartDate);
            if (rowEnd && rowEnd < filterStart) includeRow = false;
          }
          if (includeRow && filterEndDate && filterEndDate !== "") {
            var filterEnd = new Date(filterEndDate);
            if (rowStart && rowStart > filterEnd) includeRow = false;
          }
        }
      }
      
      if (includeRow) {
        dataFilter.push(SederhanakanBaris(row, i + 7));
      }
    }
    
    // Simpan ke cache jika tanpa filter
    if (isNoFilter) {
      PROJECT_DATA_CACHE = dataFilter;
      CACHE_TIMESTAMP = now;
      Logger.log("Cache di-update - " + dataFilter.length + " items");
    }
    
    return dataFilter;
  } catch (e) {
    Logger.log("Error ambilDataProject: " + e.toString());
    return { error: e.toString() };
  }
}

// ======================== AMBIL DATA PROJECT DENGAN FILTER ========================
function ambilDataProjectDenganFilter(filterProject, filterDivision, filterPIC, filterStartDate, filterEndDate) {
  var params = {
    projectGoal: filterProject,
    division: filterDivision,
    pic: filterPIC,
    startDate: filterStartDate,
    endDate: filterEndDate
  };
  return ambilDataProject(params);
}

function SederhanakanBaris(row, nomorBarisAsli) {
  var startDateString = "", endDateString = "";
  try {
    if (row[7] && row[7] !== "") startDateString = Utilities.formatDate(new Date(row[7]), Session.getScriptTimeZone(), "yyyy-MM-dd");
    if (row[8] && row[8] !== "") endDateString = Utilities.formatDate(new Date(row[8]), Session.getScriptTimeZone(), "yyyy-MM-dd");
  } catch (err) {}
  
  return {
    barisSpreadsheet: nomorBarisAsli,
    no: row[0],
    actionPlan: row[1],
    outcome: row[2],
    projectGoal: row[3],
    division: row[4],
    pic: row[5] || "",
    priority: row[6],
    startDate: startDateString,
    endDate: endDateString,
    workDays: row[9],
    status: row[10] || "Not Started",
    calendarEventId: row[11] || ""
  };
}

// ======================== CRUD TASKS ========================
function simpanFormDatabase(dataKirim) {
  try {
    var profil = dapatkanProfilUser();
    if (profil.error) return "Akses Ditolak: " + profil.error;
    if (!dataKirim.actionPlan || dataKirim.actionPlan.trim() === "") return "Gagal: Action Plan tidak boleh kosong!";
    
    var result;
    if (dataKirim.barisSpreadsheet && dataKirim.barisSpreadsheet !== "") {
      result = editDataDiSheets(dataKirim);
    } else {
      result = tambahDataKeSheets(dataKirim);
    }
    
    invalidateDataCache();
    return result;
  } catch (e) {
    return "Error: " + e.toString();
  }
}

function tambahDataKeSheets(dataForm) {
  try {
    var profil = dapatkanProfilUser();
    
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_PROJECT);
    if (!sheet) return "Error: Sheet tidak ditemukan!";
    
    cekDanTambahKolomCalendarId();
    
    sheet.insertRowBefore(7);
    var kolomTerakhir = sheet.getLastColumn();
    
    var rangeSumberFormat = sheet.getRange(8, 1, 1, kolomTerakhir);
    var rangeTujuanFormat = sheet.getRange(7, 1, 1, kolomTerakhir);
    rangeSumberFormat.copyTo(rangeTujuanFormat, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    rangeTujuanFormat.clearDataValidations();
    
    var startDateFormated = dataForm.startDate ? new Date(dataForm.startDate) : "";
    var endDateFormated = dataForm.endDate ? new Date(dataForm.endDate) : "";
    if (endDateFormated) endDateFormated.setHours(23, 59, 59, 999);
    
    var picFinal = dataForm.pic;
    if (profil.role === "PIC") {
      picFinal = profil.namaPIC;
    }
    
    var workDaysValue = 0;
    if (dataForm.startDate && dataForm.endDate) {
      workDaysValue = hitungHariKerja(dataForm.startDate, dataForm.endDate);
    }
    
    var calendarEventId = "";
    if (picFinal && dataForm.startDate && dataForm.endDate) {
      calendarEventId = buatEventCalendar(
        picFinal, dataForm.actionPlan, dataForm.projectGoal,
        dataForm.division, dataForm.outcome, dataForm.priority,
        dataForm.startDate, dataForm.endDate
      );
      Logger.log("Event Calendar dibuat dengan ID: " + calendarEventId);
    }
    
    sheet.getRange(7, 1).setFormula('=IF(ISNUMBER(A8), A8+1, 1)');
    sheet.getRange(7, 2).setValue(dataForm.actionPlan);
    sheet.getRange(7, 3).setValue(dataForm.outcome);
    sheet.getRange(7, 4).setValue(dataForm.projectGoal);
    sheet.getRange(7, 5).setValue(dataForm.division);
    sheet.getRange(7, 6).setValue(picFinal || "");
    sheet.getRange(7, 7).setValue(dataForm.priority);
    sheet.getRange(7, 8).setValue(startDateFormated);
    sheet.getRange(7, 9).setValue(endDateFormated);
    sheet.getRange(7, 10).setValue(workDaysValue);
    sheet.getRange(7, 11).setValue(dataForm.status || "Not Started");
    
    if (calendarEventId && calendarEventId !== "") {
      sheet.getRange(7, 12).setValue(calendarEventId);
      Logger.log("Event ID tersimpan di spreadsheet: " + calendarEventId);
    }
    
    SpreadsheetApp.flush();
    invalidateDataCache();
    
    return "Sukses menambahkan tugas! " + (calendarEventId ? "Event calendar telah dibuat." : "Tapi event calendar GAGAL dibuat. Periksa izin kalender PIC.");
  } catch (error) {
    return "Gagal: " + error.toString();
  }
}

function editDataDiSheets(dataForm) {
  try {
    var profil = dapatkanProfilUser();
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_PROJECT);
    var barisTarget = parseInt(dataForm.barisSpreadsheet);
    if (isNaN(barisTarget) || barisTarget < 7) return "Error: Baris tidak valid!";
    
    var dataEksisting = sheet.getRange(barisTarget, 1, 1, 12).getValues()[0];
    var picLama = dataEksisting[5];
    var calendarEventId = dataEksisting[11] || "";
    
    if (profil.role === "PIC" && picLama !== "" && picLama !== profil.namaPIC) {
      return "Otoritas Ditolak: Anda hanya bisa mengedit tugas milik sendiri!";
    }
    
    var picFinal = dataForm.pic || picLama;
    if (profil.role === "PIC") {
      picFinal = profil.namaPIC;
    }
    
    var actionPlanBaru = dataForm.actionPlan;
    var projectGoalBaru = dataForm.projectGoal;
    var divisionBaru = dataForm.division;
    var outcomeBaru = dataForm.outcome;
    var priorityBaru = dataForm.priority;
    var startDateBaru = dataForm.startDate ? new Date(dataForm.startDate) : (dataEksisting[7] ? new Date(dataEksisting[7]) : "");
    var endDateBaru = dataForm.endDate ? new Date(dataForm.endDate) : (dataEksisting[8] ? new Date(dataEksisting[8]) : "");
    if (endDateBaru) endDateBaru.setHours(23, 59, 59, 999);
    var statusBaru = dataForm.status;
    
    var workDaysValue = 0;
    if (startDateBaru && endDateBaru) {
      var startStr = dataForm.startDate || Utilities.formatDate(new Date(dataEksisting[7]), Session.getScriptTimeZone(), "yyyy-MM-dd");
      var endStr = dataForm.endDate || Utilities.formatDate(new Date(dataEksisting[8]), Session.getScriptTimeZone(), "yyyy-MM-dd");
      workDaysValue = hitungHariKerja(startStr, endStr);
    }
    
    sheet.getRange(barisTarget, 2).setValue(actionPlanBaru);
    sheet.getRange(barisTarget, 3).setValue(outcomeBaru);
    sheet.getRange(barisTarget, 4).setValue(projectGoalBaru);
    sheet.getRange(barisTarget, 5).setValue(divisionBaru);
    sheet.getRange(barisTarget, 6).setValue(picFinal);
    sheet.getRange(barisTarget, 7).setValue(priorityBaru);
    sheet.getRange(barisTarget, 8).setValue(startDateBaru);
    sheet.getRange(barisTarget, 9).setValue(endDateBaru);
    sheet.getRange(barisTarget, 11).setValue(statusBaru);
    sheet.getRange(barisTarget, 10).setValue(workDaysValue);
    
    var calendarResult = "";
    if (picFinal && startDateBaru && endDateBaru) {
      var startDateStr = dataForm.startDate || Utilities.formatDate(new Date(dataEksisting[7]), Session.getScriptTimeZone(), "yyyy-MM-dd");
      var endDateStr = dataForm.endDate || Utilities.formatDate(new Date(dataEksisting[8]), Session.getScriptTimeZone(), "yyyy-MM-dd");
      
      if (calendarEventId && calendarEventId !== "") {
        var updated = updateEventCalendar(calendarEventId, picFinal, actionPlanBaru, projectGoalBaru, divisionBaru, outcomeBaru, priorityBaru, startDateStr, endDateStr);
        if (updated) {
          calendarResult = " Calendar berhasil diupdate.";
        } else {
          var newEventId = buatEventCalendar(picFinal, actionPlanBaru, projectGoalBaru, divisionBaru, outcomeBaru, priorityBaru, startDateStr, endDateStr);
          if (newEventId) {
            sheet.getRange(barisTarget, 12).setValue(newEventId);
            calendarResult = " Calendar baru dibuat (update gagal).";
          }
        }
      } else if (picFinal) {
        var newEventId = buatEventCalendar(picFinal, actionPlanBaru, projectGoalBaru, divisionBaru, outcomeBaru, priorityBaru, startDateStr, endDateStr);
        if (newEventId) {
          sheet.getRange(barisTarget, 12).setValue(newEventId);
          calendarResult = " Calendar baru dibuat.";
        }
      }
    }
    
    SpreadsheetApp.flush();
    invalidateDataCache();
    
    return "Sukses update data!" + calendarResult;
  } catch (error) {
    return "Gagal: " + error.toString();
  }
}

function updateStatusKanban(barisSpreadsheet, statusBaru) {
  try {
    var profil = dapatkanProfilUser();
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_PROJECT);
    var row = parseInt(barisSpreadsheet);
    if (isNaN(row) || row < 7) return "Error: Baris tidak valid";
    
    var picLama = sheet.getRange(row, 6).getValue();
    
    if (profil.role === "PIC" && picLama !== "" && picLama !== profil.namaPIC) {
      return "Gagal: Anda hanya bisa mengupdate status tugas milik sendiri!";
    }
    if (profil.role === "PIC" && (picLama === "" || !picLama)) {
      sheet.getRange(row, 6).setValue(profil.namaPIC);
    }
    
    sheet.getRange(row, 11).setValue(statusBaru);
    SpreadsheetApp.flush();
    invalidateDataCache();
    return "Sukses";
  } catch(e) {
    return e.toString();
  }
}

function bulkUpdateStatusKanban(barisArray, statusBaru) {
  try {
    var profil = dapatkanProfilUser();
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_PROJECT);
    
    if (!Array.isArray(barisArray)) {
      return "Error: Parameter harus array";
    }
    
    var rows = barisArray.map(function(item) { return parseInt(item); }).filter(function(r) { return !isNaN(r) && r >= 7; });
    if (rows.length === 0) return "Tidak ada baris valid";
    
    for (var i = 0; i < rows.length; i++) {
      var picLama = sheet.getRange(rows[i], 6).getValue();
      if (profil.role === "PIC" && picLama !== "" && picLama !== profil.namaPIC) {
        continue;
      }
      if (profil.role === "PIC" && (picLama === "" || !picLama)) {
        sheet.getRange(rows[i], 6).setValue(profil.namaPIC);
      }
      sheet.getRange(rows[i], 11).setValue(statusBaru);
    }
    
    SpreadsheetApp.flush();
    invalidateDataCache();
    return "Sukses update " + rows.length + " data";
  } catch(e) {
    return e.toString();
  }
}

function hapusData(barisSpreadsheet) {
  try {
    var profil = dapatkanProfilUser();
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_PROJECT);
    var row = parseInt(barisSpreadsheet);
    if (isNaN(row) || row < 7) return "Error: Baris tidak valid";
    
    var data = sheet.getRange(row, 1, 1, 12).getValues()[0];
    var picName = data[5];
    var calendarEventId = data[11] || "";
    var taskTitle = data[1];
    var projectGoal = data[3];
    var startDate = data[7];
    var endDate = data[8];
    
    if (profil.role === "PIC" && picName !== profil.namaPIC) {
      return "Otoritas Ditolak: Anda hanya bisa menghapus tugas milik sendiri!";
    }
    
    var calendarResult = "";
    if (picName && taskTitle) {
      var deleted = hapusEventCalendar(calendarEventId, picName, taskTitle, projectGoal, startDate, endDate);
      calendarResult = deleted ? "✓ Event calendar berhasil dihapus." : "✗ Event calendar GAGAL dihapus! Periksa izin kalender PIC: " + picName;
      Logger.log("Hapus data - PIC: " + picName + ", Hasil: " + calendarResult);
    }
    
    sheet.deleteRow(row);
    SpreadsheetApp.flush();
    invalidateDataCache();
    return "Sukses menghapus tugas! " + calendarResult;
  } catch(err) {
    return "Error: " + err.toString();
  }
}

// ======================== CALENDAR VIEW ========================
function ambilSemuaDataUntukCalendar() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_PROJECT);
    if (!sheet) return { error: "Sheet tidak ditemukan" };
    
    var barisTerakhir = sheet.getLastRow();
    if (barisTerakhir < 7) return [];
    
    var dataMentah = sheet.getRange(7, 1, barisTerakhir - 6, 12).getValues();
    var result = [];
    
    for (var i = 0; i < dataMentah.length; i++) {
      var row = dataMentah[i];
      var startDate = row[7] ? Utilities.formatDate(new Date(row[7]), Session.getScriptTimeZone(), "yyyy-MM-dd") : "";
      var endDate = row[8] ? Utilities.formatDate(new Date(row[8]), Session.getScriptTimeZone(), "yyyy-MM-dd") : "";
      
      result.push({
        id: "event_" + (i + 7),
        barisSpreadsheet: i + 7,
        no: row[0],
        actionPlan: row[1],
        outcome: row[2],
        projectGoal: row[3],
        division: row[4],
        pic: row[5] || "Belum Dibagikan",
        priority: row[6],
        startDate: startDate,
        endDate: endDate,
        status: row[10] || "Not Started"
      });
    }
    return result;
  } catch(e) {
    return { error: e.toString() };
  }
}

// ======================== DASHBOARD DATA ========================
function ambilDataUntukDashboard() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_PROJECT);
    if (!sheet) return { error: "Sheet tidak ditemukan" };
    
    var barisTerakhir = sheet.getLastRow();
    if (barisTerakhir < 7) return { total: 0 };
    
    var dataMentah = sheet.getRange(7, 1, barisTerakhir - 6, 12).getValues();
    var stats = {
      total: 0,
      notStarted: 0,
      inProgress: 0,
      pending: 0,
      overdue: 0,
      complete: 0,
      highPriority: 0,
      mediumPriority: 0,
      lowPriority: 0,
      perPIC: {},
      perProject: {}
    };
    
    for (var i = 0; i < dataMentah.length; i++) {
      var row = dataMentah[i];
      var status = row[10] || "Not Started";
      var priority = row[6] || "Medium";
      var pic = row[5] || "Unassigned";
      var project = row[3] || "Unknown";
      
      stats.total++;
      
      if (status === "Not Started") stats.notStarted++;
      else if (status === "In Progress") stats.inProgress++;
      else if (status === "Pending") stats.pending++;
      else if (status === "Overdue") stats.overdue++;
      else if (status === "Complete") stats.complete++;
      
      if (priority === "High") stats.highPriority++;
      else if (priority === "Medium") stats.mediumPriority++;
      else if (priority === "Low") stats.lowPriority++;
      
      if (!stats.perPIC[pic]) stats.perPIC[pic] = { total: 0, complete: 0 };
      stats.perPIC[pic].total++;
      if (status === "Complete") stats.perPIC[pic].complete++;
      
      if (!stats.perProject[project]) stats.perProject[project] = 0;
      stats.perProject[project]++;
    }
    
    var perPICArray = [];
    for (var p in stats.perPIC) {
      perPICArray.push({ nama: p, total: stats.perPIC[p].total, complete: stats.perPIC[p].complete });
    }
    perPICArray.sort(function(a, b) { return b.total - a.total; });
    
    var perProjectArray = [];
    for (var proj in stats.perProject) {
      perProjectArray.push({ name: proj, count: stats.perProject[proj] });
    }
    perProjectArray.sort(function(a, b) { return b.count - a.count; });
    
    return {
      total: stats.total,
      notStarted: stats.notStarted,
      inProgress: stats.inProgress,
      pending: stats.pending,
      overdue: stats.overdue,
      complete: stats.complete,
      highPriority: stats.highPriority,
      mediumPriority: stats.mediumPriority,
      lowPriority: stats.lowPriority,
      perPIC: perPICArray,
      topProjects: perProjectArray.slice(0, 10)
    };
  } catch(e) {
    return { error: e.toString() };
  }
}

// ======================== AI AGENT ENDPOINTS ========================
function ambilDataMentahUntukAI() {
  var profil = dapatkanProfilUser();
  if (profil.role !== "Super Admin") return { error: "Akses ditolak" };
  
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_PROJECT);
  if (!sheet) return { error: "Sheet tidak ditemukan" };
  
  var barisTerakhir = sheet.getLastRow();
  if (barisTerakhir < 7) return [];
  
  var dataMentah = sheet.getRange(7, 1, barisTerakhir - 6, 12).getValues();
  return dataMentah.map(function(row, idx) {
    return {
      no: row[0],
      actionPlan: row[1],
      outcome: row[2],
      projectGoal: row[3],
      division: row[4],
      pic: row[5],
      priority: row[6],
      startDate: row[7] ? row[7].toString() : null,
      endDate: row[8] ? row[8].toString() : null,
      workDays: row[9],
      status: row[10],
      created_at: new Date().toISOString()
    };
  });
}

function simpanHasilAnalisisAI(judulAnalisis, kontenAnalisis, tipeAnalisis) {
  var profil = dapatkanProfilUser();
  if (profil.role !== "Super Admin") return { error: "Akses ditolak" };
  
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("AIAnalysis");
  if (!sheet) {
    sheet = ss.insertSheet("AIAnalysis");
    sheet.getRange(1, 1, 1, 5).setValues([["Tanggal", "Judul", "Tipe", "Konten", "Dibuat Oleh"]]);
  }
  
  sheet.appendRow([new Date().toISOString(), judulAnalisis, tipeAnalisis, kontenAnalisis, profil.email]);
  return { success: true };
}

// ======================== FUNGSI UNTUK KANBAN ========================
function ambilDataUntukKanban() { 
  return ambilDataProject(null);
}

// ======================== FUNGSI DEBUG ========================
function debugHapusCalendar(barisSpreadsheet) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_PROJECT);
    var row = parseInt(barisSpreadsheet);
    var data = sheet.getRange(row, 1, 1, 12).getValues()[0];
    
    var picName = data[5];
    var calendarEventId = data[11] || "";
    var taskTitle = data[1];
    var projectGoal = data[3];
    var startDate = data[7];
    var endDate = data[8];
    
    var output = "=== DEBUG INFO ===\n";
    output += "PIC: " + picName + "\n";
    output += "Task Title: " + taskTitle + "\n";
    output += "Project Goal: " + projectGoal + "\n";
    output += "Start Date: " + startDate + "\n";
    output += "End Date: " + endDate + "\n";
    output += "Calendar Event ID: " + (calendarEventId || "(KOSONG)") + "\n";
    
    var emailTarget = getEmailFromNamaPIC(picName);
    output += "Email Target: " + (emailTarget || "(TIDAK DITEMUKAN)") + "\n";
    
    if (emailTarget) {
      var cal = dapatkanKalenderUser(emailTarget);
      var start = new Date(startDate);
      var end = new Date(endDate);
      end.setHours(23, 59, 59, 999);
      var events = cal.getEvents(start, end);
      
      output += "Jumlah event dalam rentang tanggal: " + events.length + "\n";
      for (var i = 0; i < events.length; i++) {
        output += "  Event " + (i+1) + ": " + events[i].getTitle() + " (ID: " + events[i].getId() + ")\n";
      }
    }
    
    return output;
  } catch(e) {
    return "Error debug: " + e.toString();
  }
}

function debugCekUserByEmail() {
  loadMapUserFromSheet(true);
  
  var emailToCheck = "arah.hara.89@gmail.com";
  var result = "=== DEBUG MAP_USER ===\n";
  result += "Total users: " + Object.keys(MAP_USER).length + "\n\n";
  result += "Daftar semua email di MAP_USER:\n";
  
  for (var email in MAP_USER) {
    result += "- " + email + " → " + MAP_USER[email].nama + " (" + MAP_USER[email].role + ")\n";
  }
  
  result += "\n=== CEK USER SPESIFIK ===\n";
  var emailLower = emailToCheck.toLowerCase();
  
  if (MAP_USER[emailLower]) {
    result += "✅ " + emailToCheck + " DITEMUKAN!\n";
    result += "Nama: " + MAP_USER[emailLower].nama + "\n";
    result += "Role: " + MAP_USER[emailLower].role;
  } else {
    result += "❌ " + emailToCheck + " TIDAK DITEMUKAN!\n";
  }
  
  return result;
}

function debugCekSheetMasterPerson() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_MASTER_PERSON);
    
    if (!sheet) {
      return "❌ Sheet MasterPerson TIDAK DITEMUKAN!";
    }
    
    var data = sheet.getDataRange().getValues();
    var result = "=== ISI SHEET MASTER PERSON ===\n";
    result += "Total baris: " + data.length + "\n\n";
    
    for (var i = 0; i < data.length; i++) {
      var row = data[i];
      result += "Baris " + (i+1) + ": ";
      result += "Nama='" + (row[0] || "") + "', ";
      result += "Email='" + (row[1] || "") + "', ";
      result += "Role='" + (row[2] || "(kosong)") + "'\n";
    }
    
    return result;
  } catch(e) {
    return "Error: " + e.toString();
  }
}

function debugCekUserSpesifik() {
  loadMapUserFromSheet(true);
  
  var emailYangDicari = "arah.hara.89@gmail.com";
  var emailLogin = Session.getActiveUser().getEmail();
  
  var result = "=== EMAIL YANG LOGIN ===\n";
  result += "Email dari Session: '" + emailLogin + "'\n\n";
  
  result += "=== EMAIL YANG DICARI ===\n";
  result += "Email di sheet: '" + emailYangDicari + "'\n\n";
  
  result += "=== APAKAH SAMA? ===\n";
  if (emailLogin === emailYangDicari) {
    result += "✅ SAMA PERSIS!\n";
  } else {
    result += "❌ BEDA! Perhatikan huruf besar/kecil!\n";
    result += "Perbedaan: '" + emailLogin + "' vs '" + emailYangDicari + "'\n";
  }
  
  result += "\n=== DATA USER DI MAP_USER ===\n";
  if (MAP_USER[emailYangDicari]) {
    result += "✅ User ditemukan!\n";
    result += "Nama: " + MAP_USER[emailYangDicari].nama + "\n";
    result += "Role: " + MAP_USER[emailYangDicari].role;
  } else {
    result += "❌ User TIDAK ditemukan di MAP_USER!\n\n";
    result += "Daftar semua email di MAP_USER:\n";
    for (var email in MAP_USER) {
      result += "- '" + email + "'\n";
    }
  }
  
  return result;
}

function cekEmailLoginAktual() {
  try {
    var email = Session.getActiveUser().getEmail();
    return "Email yang digunakan untuk login: '" + email + "'";
  } catch(e) {
    return "Error: " + e.toString();
  }
}

function forceRefreshUserCache() {
  loadMapUserFromSheet(true);
  return "Cache user berhasil di-refresh. Total user: " + Object.keys(MAP_USER).length;
}

function sinkronisasiAksesUserEksisting() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_MASTER_PERSON);
  if (!sheet) return;
  
  var data = sheet.getDataRange().getValues();
  var file = DriveApp.getFileById(ss.getId());
  
  for(var i = 1; i < data.length; i++){
    var email = data[i][1];
    if(email && email.toString().includes("@")){
      try {
        file.addViewer(email.toString().trim().toLowerCase());
        Logger.log("Sukses memberi akses ke: " + email);
      } catch(e) {
        Logger.log("Gagal memproses email " + email + ": " + e.toString());
      }
    }
  }
}

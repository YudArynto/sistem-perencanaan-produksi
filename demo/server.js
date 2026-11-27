// ===== Common.gs =====
/**
 * FUNGSI ROUTING UTAMA (doGet)
 * Melakukan render halaman HTML berdasarkan parameter URL ?modul=...
 */
function doGet(e) {
  var params = (e && e.parameter) ? e.parameter : {};
  var modul = params.modul;
  
  if (modul === 'sulur') {
    return HtmlService.createTemplateFromFile('Sulur')
      .evaluate()
      .setTitle('Sistem Monitoring Beam Sulur - Demo')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  } else if (modul === 'reguler') {
    return HtmlService.createTemplateFromFile('Reguler')
      .evaluate()
      .setTitle('Sistem Monitoring Reguler - Demo')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  } else {
    // Tanpa parameter, render Landing Page
    return HtmlService.createTemplateFromFile('Landing')
      .evaluate()
      .setTitle('Portal Monitoring Produksi - Demo')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }
}

/**
 * Mendapatkan URL dasar aplikasi Web App saat ini
 * Digunakan untuk link navigasi "Ganti Modul"
 */
function getScriptUrl() {
  return ScriptApp.getService().getUrl();
}

/**
 * Fungsi Penyaring Wajib untuk mencegah Error "null" saat transport data
 * (Dipindah dari Code.gs lama)
 */
function safeString(val) {
  if (val == null || val === "") return "";
  if (val instanceof Date) {
    try {
      return Utilities.formatDate(val, Session.getScriptTimeZone(), "yyyy-MM-dd");
    } catch(e) {
      return String(val);
    }
  }
  return String(val).trim();
}

/**
 * Format Header Sheet Standard
 * (Dipindah dari Code.gs lama)
 */
function formatHeaderRow(sheet) {
  const headerRange = sheet.getRange(1, 1, 1, sheet.getLastColumn());
  headerRange.setBackground("#0f172a").setFontColor("#ffffff").setFontWeight("bold").setHorizontalAlignment("center");
  sheet.setFrozenRows(1);
}

// ===== Sulur.gs =====
const SHEET_PLANNING = "Planning";
const SHEET_PROGRESS = "Progress";


function initializeSystem() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
 
  let sheetPlan = ss.getSheetByName(SHEET_PLANNING);
  if (!sheetPlan) {
    sheetPlan = ss.insertSheet(SHEET_PLANNING);
    sheetPlan.appendRow(["ID", "Nomor IKT", "Jenis Sulur", "Kategori Sulur", "Warna & Helai", "Panjang Target (m)", "Tanggal Planning", "No Mesin", "Tgl Habis Beam", "Status"]);
    formatHeaderRow(sheetPlan);
  } else {
      const header = sheetPlan.getRange("A1:J1").getValues()[0];
      if(header[3] !== "Kategori Sulur") {
          sheetPlan.insertColumnAfter(3);
          sheetPlan.getRange(1, 4).setValue("Kategori Sulur");
          sheetPlan.getRange(2, 4, sheetPlan.getLastRow() || 2, 1).setValue("Reguler");
      }
      if(header[7] !== "No Mesin") {
          sheetPlan.getRange("H1:J1").setValues([["No Mesin", "Tgl Habis Beam", "Status"]]);
      }
  }
 
  let sheetProg = ss.getSheetByName(SHEET_PROGRESS);
  if (!sheetProg) {
    sheetProg = ss.insertSheet(SHEET_PROGRESS);
    sheetProg.appendRow(["ID Progress", "Nomor IKT", "Jenis Sulur", "No Beam", "Tanggal Produksi", "Panjang Dibuat (m)", "Keterangan", "Status Stok", "Tanggal Diambil"]);
    formatHeaderRow(sheetProg);
  } else {
      const header = sheetProg.getRange(1, 1, 1, sheetProg.getLastColumn()).getValues()[0];
      if(header[2] !== "Jenis Sulur") {
          sheetProg.insertColumnAfter(2);
          sheetProg.getRange(1, 3).setValue("Jenis Sulur");
          if(sheetProg.getLastRow() > 1) sheetProg.getRange(2, 3, sheetProg.getLastRow() - 1, 1).setValue("Songket");
          sheetProg.getRange("A1:I1").setValues([["ID Progress", "Nomor IKT", "Jenis Sulur", "No Beam", "Tanggal Produksi", "Panjang Dibuat (m)", "Keterangan", "Status Stok", "Tanggal Diambil"]]);
      }
  }
}


function getMonitoringData() {
  initializeSystem();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
 
  const sheetPlan = ss.getSheetByName(SHEET_PLANNING);
  const sheetProg = ss.getSheetByName(SHEET_PROGRESS);
 
  const planData = sheetPlan.getDataRange().getValues();
  const progData = sheetProg.getDataRange().getValues();
 
  const progressMap = {};
  const progressList = [];
 
  // Baca Sheet Progress
  for (let i = 1; i < progData.length; i++) {
    const row = progData[i];
    if (!row[0]) continue; // Lewati baris kosong seutuhnya
   
    const idProg = safeString(row[0]);
    const noIkt = safeString(row[1]);
    const jenis = safeString(row[2]) || "Songket";
    const noBeam = safeString(row[3]);
    const tgl = safeString(row[4]);
    const panjang = parseFloat(row[5]) || 0;
    const ket = safeString(row[6]);
    const statusStok = safeString(row[7]) || "Tersedia di Gudang";
    const tglAmbil = safeString(row[8]);
   
    const aggregateKey = noIkt + "_" + jenis;
    if (!progressMap[aggregateKey]) progressMap[aggregateKey] = 0;
    progressMap[aggregateKey] += panjang;
   
    progressList.push({ idProgress: idProg, noIkt: noIkt, jenis: jenis, noBeam: noBeam, tanggal: tgl, panjang: panjang, keterangan: ket, statusStok: statusStok, tanggalDiambil: tglAmbil });
  }
 
  // Baca Sheet Planning dan Gabungkan
  const result = [];
  for (let j = 1; j < planData.length; j++) {
    const row = planData[j];
    if (!row[0]) continue;
   
    const id = safeString(row[0]);
    const noIkt = safeString(row[1]);
    const jenis = safeString(row[2]);
    const kategori = safeString(row[3]) || "Reguler";
    const warna = safeString(row[4]);
    const target = parseFloat(row[5]) || 0;
    const tanggal = safeString(row[6]);
    const noMesin = safeString(row[7]);
    const tglHabis = safeString(row[8]);
   
    const aggregateKey = noIkt + "_" + jenis;
    const totalDibuat = progressMap[aggregateKey] || 0;
   
    let sisa = target - totalDibuat;
    if (sisa < 0) sisa = 0;
   
    const persentase = target > 0 ? parseFloat(((totalDibuat / target) * 100).toFixed(1)) : 0;
   
    let statusLabel = "Belum Lunas", statusCode = "red";
    if (sisa === 0) { statusLabel = "Lunas"; statusCode = "green"; }
    else if (sisa <= 1000) { statusLabel = "Hampir Lunas"; statusCode = "yellow"; }
   
    result.push({ id: id, noIkt: noIkt, jenis: jenis, kategori: kategori, warna: warna, target: target, tanggal: tanggal, noMesin: noMesin, tglHabis: tglHabis, totalDibuat: totalDibuat, sisa: sisa, persentase: persentase, statusLabel: statusLabel, statusCode: statusCode });
  }
 
  return { monitoring: result, rawProgress: progressList };
}


function getPlanningData() {
  initializeSystem();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_PLANNING);
  const data = sheet.getDataRange().getValues();
  const result = [];
 
  for (let i = 1; i < data.length; i++) {
    if (!data[i][0]) continue;
    result.push({
      id: safeString(data[i][0]),
      noIkt: safeString(data[i][1]),
      jenis: safeString(data[i][2]),
      kategori: safeString(data[i][3]) || "Reguler",
      warna: safeString(data[i][4]),
      target: parseFloat(data[i][5]) || 0,
      tanggal: safeString(data[i][6]),
      noMesin: safeString(data[i][7]),
      tglHabis: safeString(data[i][8])
    });
  }
  return result;
}


function savePlanning(payload) {
  initializeSystem();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_PLANNING);
  const data = sheet.getDataRange().getValues();
 
  for (let i = 1; i < data.length; i++) {
    if (safeString(data[i][1]).toLowerCase() === payload.noIkt.toString().trim().toLowerCase() &&
        safeString(data[i][2]) === payload.jenis.toString().trim()) {
      throw new Error("Nomor IKT " + payload.noIkt + " dengan jenis " + payload.jenis + " sudah terdaftar!");
    }
  }
 
  sheet.appendRow([
    "PLN-" + Date.now(),
    payload.noIkt.trim(),
    payload.jenis,
    payload.kategori,
    payload.warna,
    payload.target,
    payload.tanggal,
    payload.noMesin,
    payload.tglHabis,
    "Belum Lunas"
  ]);
 
  return { success: true, message: "Planning IKT " + payload.noIkt + " berhasil disimpan!" };
}


function updatePlanning(payload) {
    initializeSystem();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_PLANNING);
    const data = sheet.getDataRange().getValues();
   
    let targetRowIndex = -1;
    for (let i = 1; i < data.length; i++) {
      if (safeString(data[i][0]) === payload.id) { targetRowIndex = i + 1; break; }
    }


    if (targetRowIndex !== -1) {
        sheet.getRange(targetRowIndex, 2).setValue(payload.noIkt.trim());
        sheet.getRange(targetRowIndex, 3).setValue(payload.jenis);
        sheet.getRange(targetRowIndex, 4).setValue(payload.kategori);
        sheet.getRange(targetRowIndex, 5).setValue(payload.warna);
        sheet.getRange(targetRowIndex, 6).setValue(payload.target);
        sheet.getRange(targetRowIndex, 7).setValue(payload.tanggal);
        sheet.getRange(targetRowIndex, 8).setValue(payload.noMesin);
        sheet.getRange(targetRowIndex, 9).setValue(payload.tglHabis);
       
        updatePlanningStatus(payload.noIkt.trim(), payload.jenis);
       
        return { success: true, message: "Data Planning " + payload.noIkt + " berhasil diperbarui!" };
    } else {
        throw new Error("Data dengan ID tersebut tidak ditemukan!");
    }
}


function deletePlanning(id) {
  initializeSystem();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetPlan = ss.getSheetByName(SHEET_PLANNING);
  const sheetProg = ss.getSheetByName(SHEET_PROGRESS);
 
  const planRows = sheetPlan.getDataRange().getValues();
  let noIktToDelete = "", jenisToDelete = "";
  let targetRowIndex = -1;
 
  for (let i = 1; i < planRows.length; i++) {
    if (safeString(planRows[i][0]) === id) {
        noIktToDelete = safeString(planRows[i][1]);
        jenisToDelete = safeString(planRows[i][2]);
        targetRowIndex = i + 1;
        break;
    }
  }
 
  if (targetRowIndex !== -1) {
    sheetPlan.deleteRow(targetRowIndex);
    if (noIktToDelete) {
      let progRows = sheetProg.getDataRange().getValues();
      for (let j = progRows.length - 1; j >= 1; j--) {
        if (safeString(progRows[j][1]) === noIktToDelete && safeString(progRows[j][2]) === jenisToDelete) {
            sheetProg.deleteRow(j + 1);
        }
      }
    }
    return { success: true, message: "Data planning dan progressnya dihapus!" };
  } else throw new Error("Data planning tidak ditemukan!");
}


function saveProgress(payload) {
  initializeSystem();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetProg = ss.getSheetByName(SHEET_PROGRESS);
 
  sheetProg.appendRow([
    "PRG-" + Date.now(),
    payload.noIkt.trim(),
    payload.jenis,
    payload.noBeam.trim(),
    payload.tanggal,
    payload.panjang,
    payload.keterangan ? payload.keterangan.trim() : "-",
    "Tersedia di Gudang",
    ""
  ]);
 
  updatePlanningStatus(payload.noIkt, payload.jenis);
  return { success: true, message: "Laporan pembuatan beam sulur masuk gudang!" };
}


function updateProgress(payload) {
  initializeSystem();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetProg = ss.getSheetByName(SHEET_PROGRESS);
  const data = sheetProg.getDataRange().getValues();
 
  let targetRowIndex = -1;
  let ikt = "", jenis = "";
  for (let i = 1; i < data.length; i++) {
    if (safeString(data[i][0]) === payload.idProgress) {
      targetRowIndex = i + 1;
      ikt = safeString(data[i][1]);
      jenis = safeString(data[i][2]);
      break;
    }
  }
 
  if (targetRowIndex !== -1) {
    sheetProg.getRange(targetRowIndex, 4).setValue(payload.noBeam.trim());
    sheetProg.getRange(targetRowIndex, 5).setValue(payload.tanggal);
    sheetProg.getRange(targetRowIndex, 6).setValue(payload.panjang);
    sheetProg.getRange(targetRowIndex, 7).setValue(payload.keterangan ? payload.keterangan.trim() : "-");
   
    updatePlanningStatus(ikt, jenis);
    return { success: true, message: "Data Beam Sulur di Gudang diperbarui!" };
  } else {
    throw new Error("ID Beam Sulur tidak ditemukan!");
  }
}


function deleteProgress(idProgress) {
  initializeSystem();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetProg = ss.getSheetByName(SHEET_PROGRESS);
  const data = sheetProg.getDataRange().getValues();
 
  let targetRowIndex = -1;
  let ikt = "", jenis = "";
  for (let i = 1; i < data.length; i++) {
    if (safeString(data[i][0]) === idProgress) {
      targetRowIndex = i + 1;
      ikt = safeString(data[i][1]);
      jenis = safeString(data[i][2]);
      break;
    }
  }


  if (targetRowIndex !== -1) {
      sheetProg.deleteRow(targetRowIndex);
      updatePlanningStatus(ikt, jenis);
      return { success: true, message: "Data Beam berhasil dihapus dari Stok!" };
  } else {
      throw new Error("ID Progress tidak ditemukan!");
  }
}


function takeProgressBeam(idProgress, tanggalDiambil) {
  initializeSystem();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetProg = ss.getSheetByName(SHEET_PROGRESS);
  const data = sheetProg.getDataRange().getValues();
 
  let found = false;
  for (let i = 1; i < data.length; i++) {
    if (safeString(data[i][0]) === idProgress) {
      sheetProg.getRange(i + 1, 8).setValue("Sudah Diambil/Diproses");
      sheetProg.getRange(i + 1, 9).setValue(tanggalDiambil);
      found = true;
      break;
    }
  }
 
  if (found) return { success: true, message: "Beam sulur berhasil diambil untuk warping!" };
  else throw new Error("ID Beam tidak ditemukan di database!");
}


function updatePlanningStatus(noIkt, jenis) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetPlan = ss.getSheetByName(SHEET_PLANNING);
  const sheetProg = ss.getSheetByName(SHEET_PROGRESS);
 
  const planRows = sheetPlan.getDataRange().getValues();
  const progRows = sheetProg.getDataRange().getValues();
 
  let totalDibuat = 0;
  for (let i = 1; i < progRows.length; i++) {
    if (safeString(progRows[i][1]) === noIkt && safeString(progRows[i][2]) === jenis) {
        totalDibuat += parseFloat(progRows[i][5]) || 0;
    }
  }
 
  for (let j = 1; j < planRows.length; j++) {
    if (safeString(planRows[j][1]) === noIkt && safeString(planRows[j][2]) === jenis) {
      const target = parseFloat(planRows[j][5]) || 0;
      const kategori = safeString(planRows[j][3]);
      const sisa = target - totalDibuat;
      let newStatus = sisa <= 0 ? "Lunas" : (sisa <= 1000 ? "Hampir Lunas" : "Belum Lunas");
     
      sheetPlan.getRange(j + 1, 10).setValue(newStatus);
     
      if (totalDibuat > 0 && kategori === "NBB" && newStatus !== "Lunas") {
          sheetPlan.getRange(j + 1, 4).setValue("Reguler");
      }
      break;
    }
  }
}

// ===== Reguler.gs =====
const SHEET_STOK_IKT_REGULER = "Stok_IKT_Reguler";
const SHEET_PLANNING_REGULER = "Planning_Reguler";
const SHEET_STOK_BEAM_REGULER = "Stok_Beam_Reguler";

function initializeSystemReguler() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // 1. Inisialisasi Sheet Stok IKT (Master Data)
  let sheetStokIkt = ss.getSheetByName(SHEET_STOK_IKT_REGULER);
  if (!sheetStokIkt) {
    sheetStokIkt = ss.insertSheet(SHEET_STOK_IKT_REGULER);
    sheetStokIkt.appendRow([
      "ID Stok", "No. IKT", "Kode Produksi", "Motif", "Panjang (m)", 
      "Jenis Benang", "Warna", "Kategori Beam (AJL/AJQ)", "MC Weaving", 
      "Tanggal RHB", "NE", "Supplier", "Status"
    ]);
    formatHeaderRow(sheetStokIkt);
  }

  // 2. Inisialisasi Sheet Planning Reguler
  let sheetPlan = ss.getSheetByName(SHEET_PLANNING_REGULER);
  if (!sheetPlan) {
    sheetPlan = ss.insertSheet(SHEET_PLANNING_REGULER);
    sheetPlan.appendRow([
      "ID Planning", "ID Stok Ref", "Kelompok Mesin", "No. IKT", "Kode Produksi", 
      "Motif", "Panjang Target (m)", "Jenis Benang", "Warna", "Kategori Beam", 
      "MC Weaving", "Tanggal RHB", "NE", "Supplier", "Status", "Panjang Aktual (m)", "Tanggal Selesai"
    ]);
    formatHeaderRow(sheetPlan);
  } else {
    // Migrasi struktur: Memastikan kolom Panjang Aktual & Tanggal Selesai ada
    const header = sheetPlan.getRange(1, 1, 1, sheetPlan.getLastColumn()).getValues()[0];
    if (header.length < 17 || header[16] !== "Tanggal Selesai") {
      sheetPlan.getRange(1, 16).setValue("Panjang Aktual (m)");
      sheetPlan.getRange(1, 17).setValue("Tanggal Selesai");
    }
  }

  // 3. Inisialisasi Sheet Stok Beam Reguler (Beam Kosong)
  let sheetStokBeam = ss.getSheetByName(SHEET_STOK_BEAM_REGULER);
  if (!sheetStokBeam) {
    sheetStokBeam = ss.insertSheet(SHEET_STOK_BEAM_REGULER);
    sheetStokBeam.appendRow(["Jenis Beam Kosong", "Jumlah Beam", "Terakhir Update"]);
    formatHeaderRow(sheetStokBeam);
    
    const defaultStok = [
      ["AJL", 0, new Date()],
      ["BEAM SKIER", 0, new Date()],
      ["AJQ", 0, new Date()]
    ];
    sheetStokBeam.getRange(2, 1, defaultStok.length, 3).setValues(defaultStok);
  }
}

// Helper untuk format header
function formatHeaderRow(sheet) {
  const range = sheet.getRange(1, 1, 1, sheet.getLastColumn());
  range.setFontWeight("bold");
  range.setBackground("#f3f4f6");
  sheet.setFrozenRows(1);
}

// Helper untuk validasi string
function safeString(val) {
  if (val == null) return "";
  if (val instanceof Date) {
    // Format date properly if it's a date object
    return Utilities.formatDate(val, Session.getScriptTimeZone(), "yyyy-MM-dd");
  }
  return String(val).trim();
}

// ==============================================
// CRUD STOK IKT (SISA IKT)
// ==============================================
function getStokIktReguler() {
  initializeSystemReguler();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_STOK_IKT_REGULER);
  const data = sheet.getDataRange().getValues();
  
  const result = [];
  for (let i = 1; i < data.length; i++) {
    if (!data[i][0]) continue;
    result.push({
      id: safeString(data[i][0]),
      noIkt: safeString(data[i][1]),
      kodeProduksi: safeString(data[i][2]),
      motif: safeString(data[i][3]),
      panjang: parseFloat(data[i][4]) || 0,
      jenisBenang: safeString(data[i][5]),
      warna: safeString(data[i][6]),
      kategoriBeam: safeString(data[i][7]),
      mcWeaving: safeString(data[i][8]),
      tanggalRhb: safeString(data[i][9]),
      ne: safeString(data[i][10]),
      supplier: safeString(data[i][11]),
      status: safeString(data[i][12]) || "Tersedia"
    });
  }
  return result;
}

function saveStokIktReguler(payload) {
  initializeSystemReguler();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_STOK_IKT_REGULER);
  const data = sheet.getDataRange().getValues();
  
  for (let i = 1; i < data.length; i++) {
    if (safeString(data[i][1]).toLowerCase() === payload.noIkt.toString().trim().toLowerCase()) {
      throw new Error("Nomor IKT " + payload.noIkt + " sudah terdaftar di Stok IKT!");
    }
  }
  
  const newId = "STK-" + Date.now();
  sheet.appendRow([
    newId,
    payload.noIkt.trim(),
    payload.kodeProduksi,
    payload.motif,
    payload.panjang,
    payload.jenisBenang,
    payload.warna,
    payload.kategoriBeam,
    payload.mcWeaving,
    payload.tanggalRhb,
    payload.ne,
    payload.supplier,
    "Tersedia"
  ]);
  
  return { success: true, message: "Stok IKT " + payload.noIkt + " berhasil disimpan!" };
}

function updateStokIktReguler(payload) {
  initializeSystemReguler();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_STOK_IKT_REGULER);
  const data = sheet.getDataRange().getValues();
  
  let targetRowIndex = -1;
  for (let i = 1; i < data.length; i++) {
    if (safeString(data[i][0]) === payload.id) { targetRowIndex = i + 1; break; }
  }

  if (targetRowIndex !== -1) {
    sheet.getRange(targetRowIndex, 2).setValue(payload.noIkt.trim());
    sheet.getRange(targetRowIndex, 3).setValue(payload.kodeProduksi);
    sheet.getRange(targetRowIndex, 4).setValue(payload.motif);
    sheet.getRange(targetRowIndex, 5).setValue(payload.panjang);
    sheet.getRange(targetRowIndex, 6).setValue(payload.jenisBenang);
    sheet.getRange(targetRowIndex, 7).setValue(payload.warna); // Update Multi Warna
    sheet.getRange(targetRowIndex, 8).setValue(payload.kategoriBeam);
    sheet.getRange(targetRowIndex, 9).setValue(payload.mcWeaving);
    sheet.getRange(targetRowIndex, 10).setValue(payload.tanggalRhb);
    sheet.getRange(targetRowIndex, 11).setValue(payload.ne);
    sheet.getRange(targetRowIndex, 12).setValue(payload.supplier);
    
    syncStokToPlanning(payload.id, payload);

    return { success: true, message: "Data Stok IKT " + payload.noIkt + " berhasil diperbarui!" };
  } else {
    throw new Error("Data Stok IKT tidak ditemukan!");
  }
}

function deleteStokIktReguler(id) {
  initializeSystemReguler();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_STOK_IKT_REGULER);
  const data = sheet.getDataRange().getValues();
  
  let targetRowIndex = -1;
  let status = "";
  for (let i = 1; i < data.length; i++) {
    if (safeString(data[i][0]) === id) { 
      targetRowIndex = i + 1; 
      status = safeString(data[i][12]);
      break; 
    }
  }
  
  if (targetRowIndex !== -1) {
    if (status === "Di-planning") {
      throw new Error("Tidak dapat menghapus Stok IKT yang sedang masuk Planning! Hapus data di Planning terlebih dahulu.");
    }
    sheet.deleteRow(targetRowIndex);
    return { success: true, message: "Data Stok IKT berhasil dihapus!" };
  } else {
    throw new Error("Data Stok IKT tidak ditemukan!");
  }
}

// ==============================================
// CRUD PLANNING REGULER
// ==============================================
function getPlanningReguler() {
  initializeSystemReguler();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetPlan = ss.getSheetByName(SHEET_PLANNING_REGULER);
  const data = sheetPlan.getDataRange().getValues();
  
  const result = [];
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (!row[0]) continue;
    
    result.push({
      id: safeString(row[0]),
      idStokRef: safeString(row[1]),
      kelompokMesin: safeString(row[2]),
      noIkt: safeString(row[3]),
      kodeProduksi: safeString(row[4]),
      motif: safeString(row[5]),
      panjang: parseFloat(row[6]) || 0,
      jenisBenang: safeString(row[7]),
      warna: safeString(row[8]),
      kategoriBeam: safeString(row[9]),
      mcWeaving: safeString(row[10]),
      tanggalRhb: safeString(row[11]),
      ne: safeString(row[12]),
      supplier: safeString(row[13]),
      status: safeString(row[14]) || "Planning",
      panjangAktual: parseFloat(row[15]) || 0,
      tanggalSelesai: safeString(row[16])
    });
  }
  return result;
}

function savePlanningReguler(payload) {
  initializeSystemReguler();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const stokSheet = ss.getSheetByName(SHEET_STOK_IKT_REGULER);
  const stokData = stokSheet.getDataRange().getValues();
  let targetStokRow = -1;
  let stokRowData = [];
  
  for (let i = 1; i < stokData.length; i++) {
    if (safeString(stokData[i][0]) === payload.idStokRef) {
      targetStokRow = i + 1;
      stokRowData = stokData[i];
      if (safeString(stokData[i][12]) === "Di-planning") {
        throw new Error("IKT ini sudah masuk ke Planning!");
      }
      break;
    }
  }
  
  if (targetStokRow === -1) throw new Error("Data Stok IKT tidak valid/tidak ditemukan!");

  const planSheet = ss.getSheetByName(SHEET_PLANNING_REGULER);
  const planData = planSheet.getDataRange().getValues();
  const noIkt = safeString(stokRowData[1]);

  for (let i = 1; i < planData.length; i++) {
    if (safeString(planData[i][3]).toLowerCase() === noIkt.toLowerCase() && 
        safeString(planData[i][2]) === payload.kelompokMesin) {
      throw new Error("Nomor IKT " + noIkt + " sudah terdaftar di Mesin " + payload.kelompokMesin + "!");
    }
  }
  
  const newId = "PLN-" + Date.now();
  planSheet.appendRow([
    newId,
    payload.idStokRef,
    payload.kelompokMesin,
    noIkt, 
    safeString(stokRowData[2]), 
    safeString(stokRowData[3]), 
    parseFloat(stokRowData[4]) || 0, 
    safeString(stokRowData[5]), 
    safeString(stokRowData[6]), 
    safeString(stokRowData[7]), 
    safeString(stokRowData[8]), 
    safeString(stokRowData[9]), 
    safeString(stokRowData[10]),
    safeString(stokRowData[11]),
    "Planning", // status awal
    "", // Panjang aktual belum ada
    ""  // Tanggal Selesai belum ada
  ]);
  
  stokSheet.getRange(targetStokRow, 13).setValue("Di-planning");
  return { success: true, message: "Planning berhasil ditarik dari Stok IKT!" };
}

function updatePlanningReguler(payload) {
  initializeSystemReguler();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_PLANNING_REGULER);
  const data = sheet.getDataRange().getValues();
  
  let targetRowIndex = -1;
  for (let i = 1; i < data.length; i++) {
    if (safeString(data[i][0]) === payload.id) { 
      targetRowIndex = i + 1; 
      break; 
    }
  }

  if (targetRowIndex !== -1) {
    sheet.getRange(targetRowIndex, 3).setValue(payload.kelompokMesin);
    return { success: true, message: "Mesin Planning berhasil diperbarui!" };
  } else {
    throw new Error("Data Planning tidak ditemukan!");
  }
}

function deletePlanningReguler(id) {
  initializeSystemReguler();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const planSheet = ss.getSheetByName(SHEET_PLANNING_REGULER);
  const planData = planSheet.getDataRange().getValues();
  
  let targetRowIndex = -1;
  let idStokRef = "";
  for (let i = 1; i < planData.length; i++) {
    if (safeString(planData[i][0]) === id) { 
      targetRowIndex = i + 1; 
      idStokRef = safeString(planData[i][1]);
      break; 
    }
  }
  
  if (targetRowIndex !== -1) {
    planSheet.deleteRow(targetRowIndex);
    if (idStokRef) {
      const stokSheet = ss.getSheetByName(SHEET_STOK_IKT_REGULER);
      const stokData = stokSheet.getDataRange().getValues();
      for (let i = 1; i < stokData.length; i++) {
        if (safeString(stokData[i][0]) === idStokRef) {
          stokSheet.getRange(i + 1, 13).setValue("Tersedia");
          break;
        }
      }
    }
    return { success: true, message: "Data planning dihapus dan IKT dikembalikan ke Stok!" };
  } else {
    throw new Error("Data planning tidak ditemukan!");
  }
}

function syncStokToPlanning(idStok, payload) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const planSheet = ss.getSheetByName(SHEET_PLANNING_REGULER);
  const planData = planSheet.getDataRange().getValues();
  
  for (let i = 1; i < planData.length; i++) {
    if (safeString(planData[i][1]) === idStok) {
      planSheet.getRange(i + 1, 4).setValue(payload.noIkt.trim());
      planSheet.getRange(i + 1, 5).setValue(payload.kodeProduksi);
      planSheet.getRange(i + 1, 6).setValue(payload.motif);
      planSheet.getRange(i + 1, 7).setValue(payload.panjang);
      planSheet.getRange(i + 1, 8).setValue(payload.jenisBenang);
      planSheet.getRange(i + 1, 9).setValue(payload.warna);
      planSheet.getRange(i + 1, 10).setValue(payload.kategoriBeam);
      planSheet.getRange(i + 1, 11).setValue(payload.mcWeaving);
      planSheet.getRange(i + 1, 12).setValue(payload.tanggalRhb);
      planSheet.getRange(i + 1, 13).setValue(payload.ne);
      planSheet.getRange(i + 1, 14).setValue(payload.supplier);
    }
  }
}

// ==============================================
// UPDATE PROGRESS & STOK BEAM
// ==============================================
function updateProgressReguler(payload) {
  initializeSystemReguler();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_PLANNING_REGULER);
  const data = sheet.getDataRange().getValues();
  
  let targetRowIndex = -1;
  for (let i = 1; i < data.length; i++) {
    if (safeString(data[i][0]) === payload.idPlanning) { 
      targetRowIndex = i + 1; 
      break; 
    }
  }

  if (targetRowIndex !== -1) {
    sheet.getRange(targetRowIndex, 15).setValue(payload.statusBaru);
    
    if (payload.panjangAktual !== undefined && payload.panjangAktual !== "") {
      sheet.getRange(targetRowIndex, 16).setValue(payload.panjangAktual);
    }
    
    // Simpan tanggal selesai berdasarkan inputan user atau hapus jika direvert
    if (payload.statusBaru === "Selesai (Siap Cucuk)") {
        let tglSelesai = payload.tanggalSelesai;
        if(!tglSelesai) {
             tglSelesai = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");
        }
        sheet.getRange(targetRowIndex, 17).setValue(tglSelesai);
    } else {
        // Jika di-revert kembali ke on proses, hapus tanggal
        sheet.getRange(targetRowIndex, 17).setValue("");
    }
    
    return { success: true, message: "Progress IKT diperbarui menjadi: " + payload.statusBaru };
  } else {
    throw new Error("Data IKT tidak ditemukan!");
  }
}

function getStokBeamReguler() {
  initializeSystemReguler();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_STOK_BEAM_REGULER);
  const data = sheet.getDataRange().getValues();
  
  const result = [];
  for (let i = 1; i < data.length; i++) {
    if (!data[i][0]) continue;
    result.push({
      jenisBeam: safeString(data[i][0]),
      jumlah: parseInt(data[i][1]) || 0,
      terakhirUpdate: safeString(data[i][2])
    });
  }
  return result;
}

function updateStokBeamReguler(payloadArray) {
  initializeSystemReguler();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_STOK_BEAM_REGULER);
  const data = sheet.getDataRange().getValues();
  const waktuUpdate = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");
  
  payloadArray.forEach(item => {
    let targetRowIndex = -1;
    for (let i = 1; i < data.length; i++) {
      if (safeString(data[i][0]) === item.jenisBeam) { 
        targetRowIndex = i + 1; 
        break; 
      }
    }
    
    if (targetRowIndex !== -1) {
      sheet.getRange(targetRowIndex, 2).setValue(item.jumlah);
      sheet.getRange(targetRowIndex, 3).setValue(waktuUpdate);
    } else {
      sheet.appendRow([item.jenisBeam, item.jumlah, waktuUpdate]);
    }
  });
  
  return { success: true, message: "Stok Beam Kosong berhasil diupdate!" };
}

// ==============================================
// WRAPPER UNTUK FRONTEND (GET ALL DATA)
// ==============================================
function getDashboardDataReguler() {
  return {
    stokIkt: getStokIktReguler(),
    planning: getPlanningReguler(),
    stokBeam: getStokBeamReguler()
  };
}
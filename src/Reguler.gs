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
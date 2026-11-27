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
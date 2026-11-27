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
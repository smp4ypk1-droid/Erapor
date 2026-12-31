/**
 * ENTRY POINT WEB APP
 * Semua otentikasi ditangani di sisi client (Index.html) via verifikasiLogin(email),
 * BUKAN di sini. Ini penting karena Session.getActiveUser().getEmail() tidak bisa
 * diandalkan untuk akun di luar domain Google Workspace pemilik script
 * (misalnya guru/orang tua yang login dengan akun Gmail pribadi).
 */
function doGet(e) {
  var template = HtmlService.createTemplateFromFile('Index');

  return template.evaluate()
      .setTitle('E-Rapor Bulanan - SMP Kristen 1 YPK')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * Fungsi pembantu untuk memuat file HTML modular (CSS/JS terpisah).
 * Contoh penggunaan di Index.html: <?!= include('Style'); ?>
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

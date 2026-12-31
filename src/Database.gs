/**
 * Pintu masuk aplikasi web.
 *
 * PENTING: berkas ini HANYA berisi doGet() dan include().
 * Seluruh logika aplikasi ada di Code.gs. Jangan menempelkan isi Code.gs
 * ke sini — Apps Script memakai satu ruang nama bersama, sehingga
 * deklarasi yang sama di dua berkas menimbulkan galat
 * "Identifier 'SPREADSHEET_ID' has already been declared".
 *
 * Bila doGet() milik Anda di proyek yang berjalan berbeda dari ini,
 * pakai milik Anda: timpa isi berkas ini dengan versi Anda sebelum
 * melakukan push pertama.
 */
function doGet(e) {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('E-Rapor SMP Kristen 1 YPK')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** Menyisipkan berkas lain ke dalam HTML, dipakai bila template dipecah. */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

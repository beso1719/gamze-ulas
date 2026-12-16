/**
 * Gamze & Ulaş nişan davetiyesi: not defteri
 * Kurulum: Google E-Tablo > Uzantılar > Apps Script > bu kodu yapıştır >
 * Dağıt > Yeni dağıtım > Web uygulaması (Yürüten: Ben, Erişim: Herkes) > adresi kopyala.
 * Notlar "Notlar" sayfasına düşer. Bir notu sitede gizlemek için D sütununa x yazın.
 */
const MAX_AD = 40, MAX_NOT = 500;

function sayfa_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('Notlar');
  if (!sh) {
    sh = ss.insertSheet('Notlar');
    sh.appendRow(['Zaman', 'İsim', 'Not', 'Gizle (x yazın)']);
    sh.setFrozenRows(1);
    sh.setColumnWidth(3, 480);
  }
  return sh;
}
function cikti_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
// = + - @ ile başlayan metin tabloda formül sayılmasın
const guvenli_ = s => (/^[=+\-@]/.test(s) ? "'" + s : s);
const temiz_ = s => String(s).replace(/^'/, '');

function doGet() {
  const satirlar = sayfa_().getDataRange().getValues().slice(1);
  const notes = satirlar
    .filter(r => r[1] && r[2] && !String(r[3]).trim())
    .map(r => ({ ad: temiz_(r[1]), not: temiz_(r[2]), t: new Date(r[0]).getTime() }))
    .reverse();
  return cikti_({ ok: true, notes });
}

function doPost(e) {
  try {
    const d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (d.hp) return cikti_({ ok: true });                 // bot tuzağı
    const ad = String(d.ad || '').trim().slice(0, MAX_AD);
    const not = String(d.not || '').trim().slice(0, MAX_NOT);
    if (!ad || !not) return cikti_({ ok: false, error: 'bos' });
    const kilit = LockService.getScriptLock();
    kilit.waitLock(8000);
    try { sayfa_().appendRow([new Date(), guvenli_(ad), guvenli_(not), '']); }
    finally { kilit.releaseLock(); }
    return cikti_({ ok: true });
  } catch (err) {
    return cikti_({ ok: false, error: String(err) });
  }
}

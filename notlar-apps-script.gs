/**
 * Gamze & Ulaş nişan davetiyesi: not defteri + yönetim
 * Notlar "Notlar" sayfasına düşer. D sütununa x yazılan not sitede gizlenir.
 * Yönetim şifresi: tabloda Davetiye > Yönetim şifresi belirle (şifre yalnızca özet olarak saklanır).
 */
const MAX_AD = 40, MAX_NOT = 500;
const P = PropertiesService.getScriptProperties();

function sayfa_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('Notlar');
  if (!sh) {
    sh = ss.insertSheet('Notlar');
    sh.appendRow(['Zaman', 'İsim', 'Not', 'Gizle (x yazın)', 'Kimlik']);
    sh.setFrozenRows(1);
    sh.setColumnWidth(3, 480);
  }
  if (!sh.getRange(1, 5).getValue()) sh.getRange(1, 5).setValue('Kimlik');
  return sh;
}
function cikti_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
// = + - @ ile başlayan metin tabloda formül sayılmasın
const guvenli_ = s => (/^[=+\-@]/.test(s) ? "'" + s : s);
const temiz_ = s => String(s).replace(/^'/, '');

/* ---------- herkese açık: notları oku / not bırak ---------- */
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
    if (d.admin) return yonetim_(d);
    if (d.hp) return cikti_({ ok: true });                 // bot tuzağı
    const ad = String(d.ad || '').trim().slice(0, MAX_AD);
    const not = String(d.not || '').trim().slice(0, MAX_NOT);
    if (!ad || !not) return cikti_({ ok: false, error: 'bos' });
    const kilit = LockService.getScriptLock();
    kilit.waitLock(8000);
    try { sayfa_().appendRow([new Date(), guvenli_(ad), guvenli_(not), '', Utilities.getUuid()]); }
    finally { kilit.releaseLock(); }
    return cikti_({ ok: true });
  } catch (err) {
    return cikti_({ ok: false, error: String(err) });
  }
}

/* ---------- yönetim ---------- */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Davetiye')
    .addItem('Yönetim şifresi belirle', 'sifreBelirle')
    .addToUi();
}

function sifreBelirle() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('Yönetim şifresi',
    'Yönetim paneline girerken kullanılacak şifreyi yazın (en az 8 karakter):', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const pw = r.getResponseText().trim();
  if (pw.length < 8) { ui.alert('Şifre en az 8 karakter olmalı. Tekrar deneyin.'); return; }
  const tuz = Utilities.getUuid();
  P.setProperties({ ADMIN_TUZ: tuz, ADMIN_OZET: ozet_(tuz, pw) });
  CacheService.getScriptCache().remove('hata');
  ui.alert('Şifre kaydedildi. Artık yönetim sayfasına bu şifreyle girebilirsiniz.');
}

function ozet_(tuz, pw) {
  return Utilities.base64Encode(
    Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, tuz + '|' + pw, Utilities.Charset.UTF_8));
}

function yetki_(pw) {
  const c = CacheService.getScriptCache();
  const hata = +(c.get('hata') || 0);
  if (hata >= 10) return 'kilit';                          // 10 yanlış denemede 15 dk kilit
  const tuz = P.getProperty('ADMIN_TUZ'), oz = P.getProperty('ADMIN_OZET');
  if (!tuz || !oz) return 'sifre-yok';
  if (ozet_(tuz, String(pw || '')) === oz) return 'ok';
  c.put('hata', String(hata + 1), 900);
  return 'yanlis';
}

// E sütununda kimliği olmayan satırlara kimlik ver
function kimlikler_(sh) {
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  const rng = sh.getRange(2, 5, n, 1), v = rng.getValues();
  let degisti = false;
  v.forEach(r => { if (!r[0]) { r[0] = Utilities.getUuid(); degisti = true; } });
  if (degisti) rng.setValues(v);
  return v.map(r => String(r[0]));
}

function yonetim_(d) {
  const y = yetki_(d.pw);
  if (y !== 'ok') return cikti_({ ok: false, error: y });
  const sh = sayfa_();
  const kilit = LockService.getScriptLock();
  kilit.waitLock(8000);
  try {
    const ids = kimlikler_(sh);
    if (d.action === 'list') {
      const v = ids.length ? sh.getRange(2, 1, ids.length, 4).getValues() : [];
      const notes = v.map((r, i) => ({
        id: ids[i], t: new Date(r[0]).getTime(), ad: temiz_(r[1]), not: temiz_(r[2]), gizli: !!String(r[3]).trim()
      })).filter(n => n.ad || n.not).reverse();
      return cikti_({ ok: true, notes });
    }
    const i = ids.indexOf(String(d.id));
    if (i < 0) return cikti_({ ok: false, error: 'yok' });
    const satir = i + 2;
    if (d.action === 'hide') sh.getRange(satir, 4).setValue('x');
    else if (d.action === 'show') sh.getRange(satir, 4).setValue('');
    else if (d.action === 'delete') sh.deleteRow(satir);
    else return cikti_({ ok: false, error: 'islem' });
    return cikti_({ ok: true });
  } finally {
    kilit.releaseLock();
  }
}

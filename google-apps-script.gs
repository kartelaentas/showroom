// ======================================================================
//  Sanal Showroom · Kartela veri kaydı (Google Apps Script)
//  1) Aşağıdaki ADMIN_SIFRE değerini kendi şifrenizle değiştirin.
//  2) Dağıt > Yeni dağıtım > Web uygulaması
//     - Yürütme: Ben
//     - Erişim: Herkes
//  3) Verilen "Web uygulaması URL"sini sitenizdeki config.js dosyasına yapıştırın.
// ======================================================================

const ADMIN_SIFRE = 'BURAYA-GUCLU-BIR-SIFRE-YAZIN';

function sayfa_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('Kartelalar');
  if (!sh) {
    sh = ss.insertSheet('Kartelalar');
    sh.appendRow(['id', 'ad', 'yas', 'cinsiyet', 'guncelleme', 'secimler']);
    sh.setFrozenRows(1);
  }
  return sh;
}

// Siteden gelen kayıtlar (her kişi tek satır; değişiklik yaptıkça güncellenir)
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const p = JSON.parse(e.postData.contents);
    const id = String(p.id || '').slice(0, 80);
    if (!id) return metin_('id yok');
    const satir = [
      id,
      String(p.ad || '').slice(0, 60),
      Number(p.yas) || '',
      String(p.cinsiyet || '').slice(0, 30),
      new Date(),
      JSON.stringify(p.secimler || {}).slice(0, 48000)
    ];
    const sh = sayfa_();
    const son = sh.getLastRow();
    let bulundu = -1;
    if (son > 1) {
      const idler = sh.getRange(2, 1, son - 1, 1).getValues();
      for (let i = 0; i < idler.length; i++) if (String(idler[i][0]) === id) { bulundu = i + 2; break; }
    }
    if (bulundu > 0) sh.getRange(bulundu, 1, 1, 6).setValues([satir]);
    else sh.appendRow(satir);
    return metin_('ok');
  } finally {
    lock.releaseLock();
  }
}

// Admin panelinin okuduğu liste (şifre gerekli)
function doGet(e) {
  if (String((e.parameter || {}).sifre || '') !== ADMIN_SIFRE) return json_({ hata: 'sifre' });
  const v = sayfa_().getDataRange().getValues();
  v.shift();
  return json_({
    kayitlar: v.map(r => ({
      id: r[0], ad: r[1], yas: r[2], cinsiyet: r[3],
      guncelleme: r[4] instanceof Date ? r[4].toISOString() : r[4],
      secimler: oku_(r[5])
    }))
  });
}

function oku_(s) { try { return JSON.parse(s); } catch (e) { return {}; } }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function metin_(t) { return ContentService.createTextOutput(t); }

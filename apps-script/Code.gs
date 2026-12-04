/**
 * 1416 Çekim Rehberi – ekip kayıtları
 * Rehberdeki işaretler ve notlar bu web uygulaması üzerinden ortak bir Google Tablosuna yazılır.
 * Kurulum: script.google.com > Yeni proje > bu kodu yapıştır > Dağıt > Yeni dağıtım > Web uygulaması
 *          Yürütme: Ben · Erişim: Herkes  → verilen /exec adresi rehbere yazılır.
 */
var KITAP_ADI = '1416 Çekim Rehberi – Ekip Kayıtları';
var ANAHTAR = /^[a-z0-9-]{1,40}$/;
var EN_COK_ANAHTAR = 400, EN_UZUN = 4000;

function kitap_() {
  var p = PropertiesService.getScriptProperties(), id = p.getProperty('KITAP');
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
  var ss = SpreadsheetApp.create(KITAP_ADI);
  p.setProperty('KITAP', ss.getId());
  return ss;
}
function sayfa_(ad, baslik) {
  var ss = kitap_(), s = ss.getSheetByName(ad);
  if (!s) { s = ss.insertSheet(ad); s.appendRow(baslik); s.setFrozenRows(1); }
  return s;
}
function durum_() {
  var v = sayfa_('durum', ['anahtar', 'deger', 'zaman', 'kisi']).getDataRange().getValues(), o = {};
  for (var i = 1; i < v.length; i++) {
    if (v[i][0] === '') continue;
    var d; try { d = JSON.parse(v[i][1]); } catch (e) { continue; }
    o[v[i][0]] = { v: d, t: Number(v[i][2]) || 0, k: String(v[i][3] || '') };
  }
  return o;
}
function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function doGet() {
  return json_({ ok: true, durum: durum_() });
}
function doPost(e) {
  var g; try { g = JSON.parse(e.postData.contents); } catch (x) { return json_({ ok: false, hata: 'govde' }); }
  var d = Array.isArray(g.d) ? g.d.slice(0, 100) : [], kisi = String(g.k || '').slice(0, 40);
  var kilit = LockService.getScriptLock();
  kilit.waitLock(20000);
  try {
    var s = sayfa_('durum', ['anahtar', 'deger', 'zaman', 'kisi']);
    var gecmis = sayfa_('gecmis', ['zaman', 'kisi', 'anahtar', 'deger']);
    var v = s.getDataRange().getValues(), satir = {};
    for (var i = 1; i < v.length; i++) satir[v[i][0]] = i + 1;
    var simdi = Date.now(), sayi = v.length - 1;
    d.forEach(function (x) {
      if (!x || typeof x.a !== 'string' || !ANAHTAR.test(x.a)) return;
      var deger = typeof x.v === 'boolean' ? x.v : (typeof x.v === 'string' ? x.v.slice(0, EN_UZUN) : null);
      if (deger === null) return;
      var kayit = [x.a, JSON.stringify(deger), simdi, kisi];
      if (satir[x.a]) s.getRange(satir[x.a], 1, 1, 4).setValues([kayit]);
      else if (sayi < EN_COK_ANAHTAR) { s.appendRow(kayit); sayi++; satir[x.a] = sayi + 1; }
      else return;
      gecmis.appendRow([new Date(simdi), kisi, x.a, typeof deger === 'string' ? deger.replace(/^([=+\-@])/, "'$1") : (deger ? 'işaretli' : 'boş')]);
    });
    SpreadsheetApp.flush();
    return json_({ ok: true, durum: durum_() });
  } finally { kilit.releaseLock(); }
}

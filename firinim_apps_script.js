/**
 * FIRINIM - 0 TL Google Ekosistemi Arka Plan Sunucusu (Google Apps Script)
 * 5 TB Google Drive + Google Sheets Canli Veritabani + Otomatik Yedekleme
 *
 * KURULUM:
 * 1. script.google.com adresinde Yeni Proje acin ve bu kodu yapistirin.
 * 2. Ust menuden "kurulumuBaslat" fonksiyonunu secip Calistir'a basin (izinleri onaylayin).
 * 3. Sag ustten Dagit -> Yeni Dagitim -> Web Uygulamasi (Erisim: Herkes) secin.
 * 4. Cikan Web App URL'sini uygulamadaki Gizli Yonetici Paneline yapistirin.
 */

const ANA_KLASOR_ADI = "Firinim_Sistem";
const FIS_KLASOR_ADI = "Fis_Fotograflari";
const YEDEK_KLASOR_ADI = "Otomatik_Yedekler";
const SHEET_ADI = "Firinim_Canli_Veritabani";

function kurulumuBaslat() {
  const anaKlasor = klasorBulVeyaOlustur(DriveApp.getRootFolder(), ANA_KLASOR_ADI);
  const fisKlasor = klasorBulVeyaOlustur(anaKlasor, FIS_KLASOR_ADI);
  const yedekKlasor = klasorBulVeyaOlustur(anaKlasor, YEDEK_KLASOR_ADI);

  let ss;
  const dosyalar = anaKlasor.getFilesByName(SHEET_ADI);
  if (dosyalar.hasNext()) {
    ss = SpreadsheetApp.open(dosyalar.next());
  } else {
    ss = SpreadsheetApp.create(SHEET_ADI);
    const dosya = DriveApp.getFileById(ss.getId());
    anaKlasor.addFile(dosya);
    DriveApp.getRootFolder().removeFile(dosya);
  }

  const sayfalar = ["Sistem_JSON", "Siparisler", "Tarifler", "Kiler_Stok", "Stok_Hareketleri", "Fisler"];
  sayfalar.forEach(function(ad) {
    if (!ss.getSheetByName(ad)) {
      ss.insertSheet(ad);
    }
  });

  // Basliklari duzenle
  baslikAyarla(ss.getSheetByName("Siparisler"), ["ID", "Tarih", "Musteri", "Urunler", "Tutar_TL", "Durum", "Odeme_Tipi", "Not"]);
  baslikAyarla(ss.getSheetByName("Kiler_Stok"), ["Malzeme_ID", "Malzeme_Adi", "Birim", "Mevcut_Stok", "Kritik_Seviye", "Birim_Fiyat_TL"]);
  baslikAyarla(ss.getSheetByName("Stok_Hareketleri"), ["Zaman", "Tip", "Malzeme", "Miktar", "Birim", "Aciklama"]);
  baslikAyarla(ss.getSheetByName("Fisler"), ["Tarih", "Tutar_TL", "Aciklama", "Drive_Linki"]);

  const props = PropertiesService.getScriptProperties();
  props.setProperty("SHEET_ID", ss.getId());
  props.setProperty("FIS_KLASOR_ID", fisKlasor.getId());
  props.setProperty("YEDEK_KLASOR_ID", yedekKlasor.getId());

  // Gece 03:00 otomatik yedekleme tetikleyicisi kur (varsa yenile)
  const tetikleyiciler = ScriptApp.getProjectTriggers();
  tetikleyiciler.forEach(function(t) {
    if (t.getHandlerFunction() === "geceOtomatikYedekAl") {
      ScriptApp.deleteTrigger(t);
    }
  });
  ScriptApp.newTrigger("geceOtomatikYedekAl")
    .timeBased()
    .everyDays(1)
    .atHour(3)
    .create();

  Logger.log("Kurulum tamamlandi! Sheet ID: " + ss.getId());
}

function klasorBulVeyaOlustur(ebeveyn, ad) {
  const iter = ebeveyn.getFoldersByName(ad);
  return iter.hasNext() ? iter.next() : ebeveyn.createFolder(ad);
}

function baslikAyarla(sheet, basliklar) {
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(basliklar);
    sheet.getRange(1, 1, 1, basliklar.length).setFontWeight("bold");
    sheet.setFrozenRows(1);
  }
}

function getSheetByIdSafe() {
  const sheetId = PropertiesService.getScriptProperties().getProperty("SHEET_ID");
  if (!sheetId) throw new Error("Once kurulumuBaslat() fonksiyonunu calistirin.");
  return SpreadsheetApp.openById(sheetId);
}

function doGet(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const ss = getSheetByIdSafe();
    const jsonSheet = ss.getSheetByName("Sistem_JSON");
    const raw = jsonSheet.getRange("A1").getValue();
    const updatedAt = jsonSheet.getRange("B1").getValue() || 0;
    const response = {
      ok: true,
      updatedAt: Number(updatedAt),
      state: raw ? JSON.parse(raw) : null
    };
    return ContentService.createTextOutput(JSON.stringify(response))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const body = JSON.parse(e.postData.contents);
    const ss = getSheetByIdSafe();

    // 1. Fis fotografi yukleme (5 TB Drive)
    if (body.action === "upload_receipt") {
      const fisKlasorId = PropertiesService.getScriptProperties().getProperty("FIS_KLASOR_ID");
      const klasor = DriveApp.getFolderById(fisKlasorId);
      const base64Data = body.imageBase64.split(",")[1] || body.imageBase64;
      const blob = Utilities.newBlob(Utilities.base64Decode(base64Data), "image/jpeg", body.fileName || ("fis_" + Date.now() + ".jpg"));
      const dosya = klasor.createFile(blob);
      const url = dosya.getUrl();

      const fisSheet = ss.getSheetByName("Fisler");
      fisSheet.appendRow([new Date().toISOString().slice(0, 10), body.amount || 0, body.note || "Market Fisi", url]);

      return ContentService.createTextOutput(JSON.stringify({ ok: true, url: url }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    // 2. Canli durum esitleme
    if (body.action === "sync_state" && body.state) {
      const jsonSheet = ss.getSheetByName("Sistem_JSON");
      const now = body.updatedAt || Date.now();
      jsonSheet.getRange("A1").setValue(JSON.stringify(body.state));
      jsonSheet.getRange("B1").setValue(now);

      tabloyaYansit(ss, body.state);

      return ContentService.createTextOutput(JSON.stringify({ ok: true, updatedAt: now }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: "Bilinmeyen islem" }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

function tabloyaYansit(ss, state) {
  // Siparisler tablosunu guncelle (Looker Studio & filtreleme icin)
  if (state.orders && Array.isArray(state.orders)) {
    const sSheet = ss.getSheetByName("Siparisler");
    sSheet.clearContents();
    sSheet.appendRow(["ID", "Tarih", "Musteri", "Urunler", "Tutar_TL", "Durum", "Odeme_Tipi", "Not"]);
    if (state.orders.length > 0) {
      const rows = state.orders.map(function(o) {
        const urunText = (o.items || []).map(function(it) { return it.qty + " " + it.unit + " " + it.name; }).join(", ");
        return [o.id, o.date, o.customer, urunText, o.finalTotal || o.total || 0, o.delivered ? "Teslim Edildi" : "Bekliyor", o.paymentStatus || "Odenmedi", o.note || ""];
      });
      sSheet.getRange(2, 1, rows.length, 8).setValues(rows);
    }
  }

  // Kiler_Stok tablosunu guncelle
  if (state.ingredients && Array.isArray(state.ingredients)) {
    const kSheet = ss.getSheetByName("Kiler_Stok");
    kSheet.clearContents();
    kSheet.appendRow(["Malzeme_ID", "Malzeme_Adi", "Birim", "Mevcut_Stok", "Kritik_Seviye", "Birim_Fiyat_TL"]);
    if (state.ingredients.length > 0) {
      const rows = state.ingredients.map(function(i) {
        return [i.id, i.name, i.baseUnit, i.stock || 0, i.minStock || 0, i.price || 0];
      });
      kSheet.getRange(2, 1, rows.length, 6).setValues(rows);
    }
  }

  // Stok_Hareketleri (Ev/Is transferi ve teslimat dusumleri)
  if (state.movements && Array.isArray(state.movements)) {
    const mSheet = ss.getSheetByName("Stok_Hareketleri");
    mSheet.clearContents();
    mSheet.appendRow(["Zaman", "Tip", "Malzeme", "Miktar", "Birim", "Aciklama"]);
    if (state.movements.length > 0) {
      const rows = state.movements.map(function(m) {
        return [m.date, m.type, m.ingredientName, m.qty, m.unit, m.note || ""];
      });
      mSheet.getRange(2, 1, rows.length, 6).setValues(rows);
    }
  }
}

function geceOtomatikYedekAl() {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const ss = getSheetByIdSafe();
    const raw = ss.getSheetByName("Sistem_JSON").getRange("A1").getValue();
    if (!raw) return;

    const yedekKlasorId = PropertiesService.getScriptProperties().getProperty("YEDEK_KLASOR_ID");
    const klasor = DriveApp.getFolderById(yedekKlasorId);
    const tarih = Utilities.formatDate(new Date(), "Europe/Istanbul", "yyyy-MM-dd_HHmm");
    klasor.createFile("firinim_yedek_" + tarih + ".json", raw, MimeType.PLAIN_TEXT);
  } finally {
    lock.releaseLock();
  }
}

/**
 * Yakamoz Bidon Takip — Sunucu Tarafı (Google Apps Script)
 * İstemci v6.41 Pro ile tam uyumlu:
 * - GIRIS, CIKIS, IADE (üretimde veya kullanılmıştan), TASI, KULLANILDI
 * - Farklı islem / tip yazımlarına ve takma adlarına dayanıklı normalizasyon
 * - istekId tekrar kontrolü (zaman aşımı / çift kayıt koruması)
 * - islem: 'oku' (AI etiket okuma, anahtar Script Properties'te)
 * - Şifre kaynak kodda değil, Script Properties (SIFRE) içinde tutulur
 */

const TZ = 'Europe/Istanbul';
const AI_MODEL = 'claude-sonnet-4-5';

function doOptions(e) {
  return ContentService
    .createTextOutput('')
    .setMimeType(ContentService.MimeType.TEXT);
}

function trNormalize(metin) {
  return String(metin || '')
    .trim()
    .replace(/İ/g, 'I')
    .replace(/ı/g, 'i')
    .replace(/Ş/g, 'S')
    .replace(/ş/g, 's')
    .replace(/Ğ/g, 'G')
    .replace(/ğ/g, 'g')
    .replace(/Ü/g, 'U')
    .replace(/ü/g, 'u')
    .replace(/Ö/g, 'O')
    .replace(/ö/g, 'o')
    .replace(/Ç/g, 'C')
    .replace(/ç/g, 'c')
    .toUpperCase()
    .replace(/[^A-Z0-9]+/g, '_')
    .replace(/^_+|_+$/g, '');
}

function islemAdiniCoz(g) {
  const ham = g.islem || g.action || g.type || (Array.isArray(g.kayitlar) ? 'islem' : '');
  const norm = trNormalize(ham);

  if (!norm || norm === 'ISLEM' || norm === 'KAYDET' || norm === 'GONDER' || norm === 'HAREKET') {
    return 'islem';
  }
  if (norm === 'LISTE' || norm === 'LISTELE' || norm === 'GETIR' || norm === 'VERI' || norm === 'SENKRON') {
    return 'liste';
  }
  if (norm === 'OKU' || norm === 'OCR' || norm === 'ETIKET_OKU' || norm === 'AI_OKU') {
    return 'oku';
  }
  if (norm === 'QRBASIM' || norm === 'QR_BASIM' || norm === 'QR_KAYDET' || norm === 'BARKOD_BASIM') {
    return 'qrbasim';
  }
  return 'islem';
}

function tipAdiniCoz(g) {
  const ham = g.tip || g.islemTipi || g.hareketTipi || g.mode || g.islem || g.action || '';
  const norm = trNormalize(ham);

  if (norm.indexOf('KULLAN') === 0 || norm === 'TUKETILDI' || norm === 'BITTI') {
    return 'KULLANILDI';
  }
  if (norm.indexOf('GIRIS') === 0 || norm === 'IN' || norm === 'KAYIT' || norm === 'EKLE') {
    return 'GIRIS';
  }
  if (norm.indexOf('CIKIS') === 0 || norm === 'OUT' || norm === 'URETIME_CIKIS' || norm === 'URETIM') {
    return 'CIKIS';
  }
  if (norm.indexOf('IADE') === 0 || norm === 'GERI_AL' || norm === 'RETURN') {
    return 'IADE';
  }
  if (norm.indexOf('TASI') === 0 || norm === 'TRANSFER' || norm === 'BOLGE_DEGISTIR' || norm === 'NAKL') {
    return 'TASI';
  }
  return 'KULLANILDI';
}

function doPost(e) {
  try {
    let raw = '{}';
    if (e && e.postData && typeof e.postData.contents === 'string' && e.postData.contents.trim()) {
      raw = e.postData.contents;
    } else if (e && e.parameter && Object.keys(e.parameter).length) {
      raw = JSON.stringify(e.parameter);
    }

    let g = {};
    try {
      g = JSON.parse(raw);
    } catch (parseErr) {
      g = {};
    }
    if (typeof g === 'string') {
      try { g = JSON.parse(g); } catch (e2) { g = {}; }
    }
    if (!g || typeof g !== 'object') {
      g = {};
    }

    const props = PropertiesService.getScriptProperties();
    const dogruSifre = (props.getProperty('SIFRE') || '').trim();
    if (!dogruSifre) {
      return jsonCevap({
        ok: false,
        hata: 'Sunucu şifresi tanımlı değil. Apps Script > Proje Ayarları > Komut Dosyası Özellikleri kısmına SIFRE ekleyin.'
      });
    }
    if (String(g.sifre || '').trim() !== dogruSifre) {
      return jsonCevap({ ok: false, hata: 'Şifre hatalı.' });
    }

    const islem = islemAdiniCoz(g);
    if (islem === 'oku') {
      return jsonCevap(etiketOkuAI(g.foto || g.image || g.base64, props));
    }

    const lock = LockService.getScriptLock();
    lock.waitLock(25000);
    try {
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      if (!ss) {
        return jsonCevap({ ok: false, hata: 'Bağlı Google E-Tablo (Spreadsheet) bulunamadı.' });
      }
      if (islem === 'liste') {
        return jsonCevap(listeGetir(ss));
      }
      if (islem === 'qrbasim') {
        return jsonCevap(qrBasimKaydet(ss, g));
      }
      return jsonCevap(islemUygula(ss, g));
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return jsonCevap({ ok: false, hata: err && err.message ? err.message : String(err) });
  }
}

function doGet(e) {
  const islem = (e && e.parameter && e.parameter.islem) ? String(e.parameter.islem).trim() : '';
  if (islem === 'liste') {
    const props = PropertiesService.getScriptProperties();
    const dogruSifre = (props.getProperty('SIFRE') || '').trim();
    const gelenSifre = (e && e.parameter && e.parameter.sifre) ? String(e.parameter.sifre).trim() : '';
    if (dogruSifre && gelenSifre === dogruSifre) {
      return jsonCevap(listeGetir(SpreadsheetApp.getActiveSpreadsheet()));
    }
  }
  return jsonCevap({ ok: true, mesaj: 'Yakamoz Bidon Takip API aktif (v6.41 uyumlu).' });
}

function jsonCevap(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function simdiStr() {
  return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
}

function sayfaGetir(ss, ad, basliklar) {
  let sh = ss.getSheetByName(ad);
  if (!sh) {
    sh = ss.insertSheet(ad);
    sh.appendRow(basliklar);
  } else if (sh.getLastRow() === 0) {
    sh.appendRow(basliklar);
  }
  return sh;
}

function listeGetir(ss) {
  const bSh = sayfaGetir(ss, 'Bidonlar', ['id', 'urun', 'tarih', 'kisi', 'mense', 'bolge', 'durum', 'giris', 'son']);
  const hSh = sayfaGetir(ss, 'Hareketler', ['zaman', 'gun', 'id', 'islem', 'urun', 'tarih', 'kisi', 'parti', 'neden', 'operator', 'kaynak', 'bolge', 'istekId']);
  const qSh = sayfaGetir(ss, 'QRBasim', ['zaman', 'onek', 'bas', 'bit', 'adet']);
  const uSh = ss.getSheetByName('Urunler');

  const bidonlar = [];
  if (bSh.getLastRow() > 1) {
    const rows = bSh.getRange(2, 1, bSh.getLastRow() - 1, 9).getValues();
    for (let i = 0; i < rows.length; i++) {
      const r = rows[i];
      const id = String(r[0] || '').trim();
      if (!id) continue;
      bidonlar.push({
        id: id,
        urun: String(r[1] || ''),
        tarih: String(r[2] || ''),
        kisi: String(r[3] || ''),
        mense: String(r[4] || ''),
        bolge: String(r[5] || ''),
        durum: String(r[6] || 'SAHADA'),
        giris: String(r[7] || ''),
        son: String(r[8] || '')
      });
    }
  }

  const hareketler = [];
  if (hSh.getLastRow() > 1) {
    const hCols = Math.min(13, Math.max(12, hSh.getLastColumn()));
    const rows = hSh.getRange(2, 1, hSh.getLastRow() - 1, hCols).getValues();
    for (let i = 0; i < rows.length; i++) {
      const r = rows[i];
      if (!r[2]) continue;
      hareketler.push({
        zaman: String(r[0] || ''),
        gun: String(r[1] || ''),
        id: String(r[2] || ''),
        islem: String(r[3] || ''),
        urun: String(r[4] || ''),
        tarih: String(r[5] || ''),
        kisi: String(r[6] || ''),
        parti: String(r[7] || ''),
        neden: String(r[8] || ''),
        operator: String(r[9] || ''),
        kaynak: String(r[10] || ''),
        bolge: String(r[11] || '')
      });
    }
  }

  const sonNo = {};
  const araliklar = [];
  if (qSh.getLastRow() > 1) {
    const rows = qSh.getRange(2, 1, qSh.getLastRow() - 1, 5).getValues();
    for (let i = 0; i < rows.length; i++) {
      const onek = String(rows[i][1] || '').trim();
      const bas = Number(rows[i][2]) || 0;
      const bit = Number(rows[i][3]) || 0;
      if (!onek) continue;
      sonNo[onek] = Math.max(sonNo[onek] || 0, bit);
      araliklar.push({ onek: onek, bas: bas, bit: bit });
    }
  }

  const urunler = [];
  if (uSh && uSh.getLastRow() > 1) {
    const rows = uSh.getRange(2, 1, uSh.getLastRow() - 1, 1).getValues();
    for (let i = 0; i < rows.length; i++) {
      const u = String(rows[i][0] || '').trim();
      if (u) urunler.push(u);
    }
  }

  return {
    ok: true,
    bidonlar: bidonlar,
    hareketler: hareketler,
    sonNo: sonNo,
    araliklar: araliklar,
    urunler: urunler
  };
}

function islemUygula(ss, g) {
  const tip = tipAdiniCoz(g);

  let hamKayitlar = g.kayitlar;
  if (typeof hamKayitlar === 'string') {
    try { hamKayitlar = JSON.parse(hamKayitlar); } catch (e) { hamKayitlar = []; }
  }
  const kayitlar = Array.isArray(hamKayitlar) ? hamKayitlar : [];
  if (!kayitlar.length) {
    return { ok: true, islenen: 0, yeni: 0, atlanan: [] };
  }

  const istekId = String(g.istekId || '').trim();
  const cache = CacheService.getScriptCache();
  if (istekId) {
    const onbellek = cache.get('REQ_' + istekId);
    if (onbellek) {
      return JSON.parse(onbellek);
    }
  }

  const bSh = sayfaGetir(ss, 'Bidonlar', ['id', 'urun', 'tarih', 'kisi', 'mense', 'bolge', 'durum', 'giris', 'son']);
  const hSh = sayfaGetir(ss, 'Hareketler', ['zaman', 'gun', 'id', 'islem', 'urun', 'tarih', 'kisi', 'parti', 'neden', 'operator', 'kaynak', 'bolge', 'istekId']);

  if (istekId && hSh.getLastRow() > 1 && hSh.getLastColumn() >= 13) {
    const basSatir = Math.max(2, hSh.getLastRow() - 999);
    const eskiIdler = hSh.getRange(basSatir, 13, hSh.getLastRow() - basSatir + 1, 1).getValues();
    for (let i = 0; i < eskiIdler.length; i++) {
      if (String(eskiIdler[i][0] || '').trim() === istekId) {
        const tekrarSonuc = { ok: true, islenen: kayitlar.length, yeni: 0, atlanan: [], tekrar: true };
        cache.put('REQ_' + istekId, JSON.stringify(tekrarSonuc), 21600);
        return tekrarSonuc;
      }
    }
  }

  const z = simdiStr();
  const gun = z.slice(0, 10);
  const parti = String(g.parti || '');
  const neden = String(g.neden || '');
  const operator = String(g.operator || '');

  const mevcutRows = bSh.getLastRow() > 1 ? bSh.getRange(2, 1, bSh.getLastRow() - 1, 9).getValues() : [];
  const rowIndexMap = {};
  for (let i = 0; i < mevcutRows.length; i++) {
    const id = String(mevcutRows[i][0] || '').trim();
    if (id) rowIndexMap[id] = i;
  }

  const gorulen = {};
  const atlanan = [];
  const yeniBidonRows = [];
  const yeniHareketRows = [];
  let degisenMevcut = false;
  let yeni = 0;
  let islenen = 0;

  for (let i = 0; i < kayitlar.length; i++) {
    const k = (typeof kayitlar[i] === 'string' || typeof kayitlar[i] === 'number')
      ? { id: String(kayitlar[i]) }
      : (kayitlar[i] || {});
    const id = String(k.id || k.bidonId || k.kod || '').trim();
    if (!id || gorulen[id]) continue;
    gorulen[id] = true;

    const idx = rowIndexMap[id];
    const varMi = idx !== undefined;
    const b = varMi ? mevcutRows[idx] : null;
    const mevcutDurum = varMi ? String(b[6] || 'SAHADA') : '';
    const mevcutBolge = varMi ? String(b[5] || '') : '';
    const yeniBolge = String(k.bolge || g.bolge || '').trim();

    if (tip === 'GIRIS') {
      if (varMi && mevcutDurum === 'URETIMDE') {
        atlanan.push({ id: id, neden: 'Üretimde, önce iade yap' });
        continue;
      }
    } else if (!varMi) {
      atlanan.push({ id: id, neden: 'Kayıtsız bidon, önce giriş yap' });
      continue;
    } else if (tip === 'CIKIS' && mevcutDurum !== 'SAHADA') {
      atlanan.push({ id: id, neden: mevcutDurum === 'KULLANILDI' ? 'Kullanıldı, önce giriş yap' : 'Zaten üretimde' });
      continue;
    } else if (tip === 'IADE' && mevcutDurum !== 'URETIMDE' && mevcutDurum !== 'KULLANILDI') {
      atlanan.push({ id: id, neden: 'Üretimde veya kullanılmış değil' });
      continue;
    } else if (tip === 'KULLANILDI' && mevcutDurum !== 'URETIMDE') {
      atlanan.push({ id: id, neden: mevcutDurum === 'KULLANILDI' ? 'Zaten kullanıldı' : 'Üretimde değil' });
      continue;
    } else if (tip === 'TASI' && !yeniBolge) {
      atlanan.push({ id: id, neden: 'Bölge boş' });
      continue;
    } else if (tip === 'TASI' && mevcutDurum !== 'SAHADA') {
      atlanan.push({ id: id, neden: mevcutDurum === 'KULLANILDI' ? 'Kullanıldı, önce giriş yap' : 'Üretimde, önce iade yap' });
      continue;
    } else if (tip === 'TASI' && mevcutBolge === yeniBolge) {
      atlanan.push({ id: id, neden: 'Zaten bu bölgede' });
      continue;
    }

    const hedefDurum = (tip === 'CIKIS') ? 'URETIMDE' : (tip === 'KULLANILDI') ? 'KULLANILDI' : 'SAHADA';
    let urun, tarih, kisi, mense, bolge;

    if (!varMi) {
      urun = String(k.urun || '');
      tarih = String(k.tarih || '');
      kisi = String(k.kisi || '');
      mense = String(k.mense || '');
      bolge = yeniBolge;
      yeniBidonRows.push([id, urun, tarih, kisi, mense, bolge, hedefDurum, z, z]);
      yeni++;
    } else {
      if (tip === 'GIRIS') {
        if (k.urun) b[1] = String(k.urun);
        if (k.tarih) b[2] = String(k.tarih);
        if (k.kisi) b[3] = String(k.kisi);
        if (k.mense) b[4] = String(k.mense);
      }
      if (yeniBolge && tip !== 'CIKIS' && tip !== 'KULLANILDI') {
        b[5] = yeniBolge;
      }
      b[6] = hedefDurum;
      b[8] = z;
      urun = String(b[1] || '');
      tarih = String(b[2] || '');
      kisi = String(b[3] || '');
      mense = String(b[4] || '');
      bolge = String(b[5] || '');
      degisenMevcut = true;
    }

    islenen++;
    yeniHareketRows.push([z, gun, id, tip, urun, tarih, kisi, parti, neden, operator, String(k.kaynak || ''), bolge, istekId]);
  }

  if (degisenMevcut && mevcutRows.length) {
    bSh.getRange(2, 1, mevcutRows.length, 9).setValues(mevcutRows);
  }
  if (yeniBidonRows.length) {
    bSh.getRange(bSh.getLastRow() + 1, 1, yeniBidonRows.length, 9).setValues(yeniBidonRows);
  }
  if (yeniHareketRows.length) {
    hSh.getRange(hSh.getLastRow() + 1, 1, yeniHareketRows.length, 13).setValues(yeniHareketRows);
  }

  const sonuc = { ok: true, islenen: islenen, yeni: yeni, atlanan: atlanan };
  if (istekId) {
    cache.put('REQ_' + istekId, JSON.stringify(sonuc), 21600);
  }
  return sonuc;
}

function qrBasimKaydet(ss, g) {
  const qSh = sayfaGetir(ss, 'QRBasim', ['zaman', 'onek', 'bas', 'bit', 'adet']);
  qSh.appendRow([simdiStr(), String(g.onek || ''), Number(g.bas) || 0, Number(g.bit) || 0, Number(g.adet) || 0]);
  return { ok: true };
}

function etiketOkuAI(b64, props) {
  const apiKey = (props.getProperty('ANTHROPIC_API_KEY') || '').trim();
  if (!apiKey) {
    return { ok: false, hata: 'Sunucuda ANTHROPIC_API_KEY tanımlı değil.' };
  }
  const hamFoto = String(b64 || '').replace(/^data:image\/[a-zA-Z0-9+.-]+;base64,/, '').trim();
  if (!hamFoto) {
    return { ok: false, hata: 'Fotoğraf verisi boş.' };
  }
  const prompt = 'Bu fotoğrafta plastik bidon üzerindeki Türkçe etiketleri oku. QR kodlu etiketi yok say. Sadece şu JSON formatında döndür: {"urun":"","tarih":"GG.AA.YYYY","kisi":"","mense":"","etiket":"kucuk|buyuk|yok","guven":"yuksek|dusuk"}';
  const resp = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
    method: 'post',
    contentType: 'application/json',
    headers: {
      'x-api-key': apiKey,
      'anthropic-version': '2023-06-01'
    },
    payload: JSON.stringify({
      model: AI_MODEL,
      max_tokens: 400,
      messages: [{
        role: 'user',
        content: [
          { type: 'image', source: { type: 'base64', media_type: 'image/jpeg', data: hamFoto } },
          { type: 'text', text: prompt }
        ]
      }]
    }),
    muteHttpExceptions: true
  });
  const code = resp.getResponseCode();
  const data = JSON.parse(resp.getContentText() || '{}');
  if (code < 200 || code >= 300) {
    return { ok: false, hata: (data.error && data.error.message) || ('AI API hatası: ' + code) };
  }
  const metin = (data.content || []).map(function(c) { return c.text || ''; }).join('').replace(/```json|```/g, '').trim();
  const jsonMatch = metin.match(/\{[\s\S]*\}/);
  return { ok: true, veri: JSON.parse(jsonMatch ? jsonMatch[0] : metin) };
}

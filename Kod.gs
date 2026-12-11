/**
 * Yakamoz Bidon Takip — Sunucu Tarafı (Google Apps Script) v6.60
 * - Okuma (islem: 'liste') KİLİTSİZ çalışır: asla "Kilitleme zaman aşımı" vermez, 9.600+ satırı ~1-2 sn'de okur.
 * - Saf JS UTC+3 tarih dönüştürme (Utilities.formatDate darboğazı tamamen kaldırıldı).
 * - Yazma işlemlerinde tüm 9.600 satır yerine YALNIZCA değişen satırlar güncellenir (~0.3-1 sn).
 * - BIDONLAR, HAREKETLER, QR_BASIM, URUNLER sekmelerini başlık satırından otomatik tanır.
 * - GIRIS, CIKIS, IADE (üretimde veya kullanılmıştan), TASI, KULLANILDI tam destekli.
 */

const TZ = 'Europe/Istanbul';
const TZ_OFFSET_MS = 3 * 60 * 60 * 1000; // Türkiye kalıcı UTC+3
const AI_MODEL_HIZLI = 'claude-haiku-5-5';   // önce hızlı model
const AI_MODEL_GUCLU = 'claude-sonnet-5-5';  // belirsizse güçlü model

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const g = JSON.parse(raw);

    const props = PropertiesService.getScriptProperties();
    const dogruSifre = (props.getProperty('SIFRE') || '').trim();
    if (!dogruSifre) {
      return jsonCevap({ ok: false, hata: 'Sunucu şifresi (SIFRE) tanımlı değil. Apps Script > Proje Ayarları > Komut Dosyası Özellikleri kısmına SIFRE ekleyin.' });
    }
    if (String(g.sifre || '').trim() !== dogruSifre) {
      return jsonCevap({ ok: false, hata: 'Şifre hatalı. Ayarlar ekranındaki şifre ile Apps Script SIFRE değeri aynı olmalı.' });
    }

    const islem = String(g.islem || '').trim();
    if (islem === 'oku') {
      return jsonCevap(etiketOkuAI(g.foto, props, g));
    }

    // OKUMA (liste): KİLİT ALMAZ — gizli sekme veya çoklu cihaz aynı anda anında okuyabilir
    if (islem === 'liste') {
      const ss = tabloAc(props);
      if (!ss) {
        return jsonCevap({ ok: false, hata: 'Google E-Tablo bulunamadı. Apps Script projesini E-Tablo içinden (Uzantılar > Apps Script) açın veya Script Properties içine SHEET_ID ekleyin.' });
      }
      return jsonCevap(listeGetir(ss, g));
    }

    // YAZMA (islem, qrbasim): Yalnızca yazma anında kısa kilit alır
    if (islem === 'islem' || islem === 'qrbasim') {
      const lock = LockService.getScriptLock();
      if (!lock.tryLock(15000)) {
        return jsonCevap({ ok: false, hata: 'Sunucu şu an başka bir kaydı işliyor, lütfen 2 saniye sonra tekrar deneyin.' });
      }
      try {
        const ss = tabloAc(props);
        if (!ss) {
          return jsonCevap({ ok: false, hata: 'Google E-Tablo bulunamadı.' });
        }
        if (islem === 'islem') {
          return jsonCevap(islemUygula(ss, g));
        }
        return jsonCevap(qrBasimKaydet(ss, g));
      } finally {
        lock.releaseLock();
      }
    }

    return jsonCevap({ ok: false, hata: 'Geçersiz işlem: ' + islem });
  } catch (err) {
    return jsonCevap({ ok: false, hata: err && err.message ? err.message : String(err) });
  }
}

function doGet() {
  return jsonCevap({ ok: true, surum: 'v6.63' });
}

function tabloAc(props) {
  const sheetId = (props.getProperty('SHEET_ID') || '').trim();
  if (sheetId) {
    return SpreadsheetApp.openById(sheetId);
  }
  return SpreadsheetApp.getActiveSpreadsheet();
}

function jsonCevap(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function formatDate(d) {
  return tarihBicimleJS(d instanceof Date ? d : new Date(d), 'yyyy-MM-dd');
}

function pad2(n) {
  return n < 10 ? '0' + n : '' + n;
}

function tarihBicimleJS(dateObj, format) {
  const t = new Date(dateObj.getTime() + TZ_OFFSET_MS);
  const y = t.getUTCFullYear();
  const m = pad2(t.getUTCMonth() + 1);
  const d = pad2(t.getUTCDate());
  if (format === 'dd.MM.yyyy') return d + '.' + m + '.' + y;
  if (format === 'yyyy-MM-dd') return y + '-' + m + '-' + d;
  const hh = pad2(t.getUTCHours());
  const mm = pad2(t.getUTCMinutes());
  const ss = pad2(t.getUTCSeconds());
  return y + '-' + m + '-' + d + ' ' + hh + ':' + mm + ':' + ss;
}

function simdiStr() {
  return tarihBicimleJS(new Date(), 'yyyy-MM-dd HH:mm:ss');
}

function hucreStr(val, tarihFormati) {
  if (val === null || val === undefined || val === '') return '';
  if (val instanceof Date && !isNaN(val.getTime())) {
    return tarihBicimleJS(val, tarihFormati || 'yyyy-MM-dd HH:mm:ss');
  }
  return String(val);
}

function normAd(s) {
  return String(s || '')
    .trim()
    .toUpperCase()
    .replace(/İ/g, 'I')
    .replace(/Ş/g, 'S')
    .replace(/Ç/g, 'C')
    .replace(/Ğ/g, 'G')
    .replace(/Ö/g, 'O')
    .replace(/Ü/g, 'U')
    .replace(/[^A-Z0-9]/g, '');
}

function sayfaSec(ss, adayIsimler, varsayilanBasliklar, olustur, zorunluBasliklar) {
  const tum = ss.getSheets();
  const adayNormlar = adayIsimler.map(normAd);
  let enIyi = null;
  let enIyiSatir = -1;

  for (let a = 0; a < adayNormlar.length; a++) {
    const hedef = adayNormlar[a];
    for (let i = 0; i < tum.length; i++) {
      if (normAd(tum[i].getName()) === hedef) {
        const satir = tum[i].getLastRow();
        if (satir > enIyiSatir) {
          enIyi = tum[i];
          enIyiSatir = satir;
        }
      }
    }
  }

  if ((!enIyi || enIyiSatir <= 1) && zorunluBasliklar && zorunluBasliklar.length) {
    for (let i = 0; i < tum.length; i++) {
      const sh = tum[i];
      if (sh.getLastRow() <= enIyiSatir || sh.getLastColumn() < zorunluBasliklar.length) continue;
      const hdr = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(normAd);
      let hepsiVar = true;
      for (let z = 0; z < zorunluBasliklar.length; z++) {
        if (hdr.indexOf(normAd(zorunluBasliklar[z])) === -1) {
          hepsiVar = false;
          break;
        }
      }
      if (hepsiVar) {
        enIyi = sh;
        enIyiSatir = sh.getLastRow();
      }
    }
  }

  if (enIyi) {
    if (enIyi.getLastRow() === 0 && varsayilanBasliklar && varsayilanBasliklar.length) {
      enIyi.appendRow(varsayilanBasliklar);
    }
    return enIyi;
  }

  if (!olustur) return null;
  const yeniSh = ss.insertSheet(adayIsimler[0]);
  if (varsayilanBasliklar && varsayilanBasliklar.length) {
    yeniSh.appendRow(varsayilanBasliklar);
  }
  return yeniSh;
}

function baslikHaritasi(sh, eslesmeler, varsayilanSirali) {
  const lastCol = sh.getLastColumn();
  const map = {};
  if (lastCol > 0 && sh.getLastRow() > 0) {
    const headers = sh.getRange(1, 1, 1, lastCol).getValues()[0];
    for (let c = 0; c < headers.length; c++) {
      const h = normAd(headers[c]);
      if (!h) continue;
      for (const alan in eslesmeler) {
        if (map[alan] === undefined && eslesmeler[alan].indexOf(h) !== -1) {
          map[alan] = c;
        }
      }
    }
  }
  if (varsayilanSirali) {
    for (let i = 0; i < varsayilanSirali.length; i++) {
      const alan = varsayilanSirali[i];
      if (map[alan] === undefined) {
        map[alan] = i;
      }
    }
  }
  const toplamSutun = Math.max(lastCol, varsayilanSirali ? varsayilanSirali.length : 0);
  return { map: map, cols: toplamSutun };
}

const BIDON_ESLESME = {
  id: ['BIDONID', 'ID', 'BIDONNO'],
  urun: ['URUN', 'URUNADI', 'STOKADI'],
  tarih: ['ETIKETTARIHI', 'TARIH', 'SERINO', 'URETIMTARIHI'],
  kisi: ['KISI', 'HAZIRLAYAN'],
  mense: ['MENSE', 'MENSEI'],
  durum: ['DURUM', 'STATU'],
  giris: ['GIRISZAMANI', 'GIRIS', 'ILKKAYIT'],
  son: ['SONHAREKET', 'SON', 'GUNCELLEME'],
  bolge: ['BOLGE', 'KONUM', 'YER']
};
const BIDON_VARSAYILAN = ['BidonID', 'Urun', 'EtiketTarihi', 'Kisi', 'Mense', 'Durum', 'GirisZamani', 'SonHareket', 'Bolge'];
const BIDON_ALAN_SIRA = ['id', 'urun', 'tarih', 'kisi', 'mense', 'durum', 'giris', 'son', 'bolge'];

const HAREKET_ESLESME = {
  zaman: ['ZAMAN', 'TARIHSAAT', 'ISLEMZAMANI'],
  gun: ['GUN', 'TARIH'],
  id: ['BIDONID', 'ID', 'BIDONNO'],
  islem: ['ISLEM', 'TIP', 'HAREKET'],
  urun: ['URUN', 'URUNADI', 'STOKADI'],
  tarih: ['ETIKETTARIHI', 'SERINO', 'URETIMTARIHI'],
  kisi: ['KISI', 'HAZIRLAYAN'],
  parti: ['PARTI', 'HAT', 'PARTIHAT'],
  neden: ['NEDEN', 'IADENEDENI', 'ACIKLAMA'],
  operator: ['OPERATOR', 'ISLEMIYAPAN', 'KULLANICI'],
  kaynak: ['KAYNAK'],
  bolge: ['BOLGE', 'KONUM', 'YER'],
  istekId: ['ISTEKID', 'REQUESTID']
};
const HAREKET_VARSAYILAN = ['Zaman', 'Gun', 'BidonID', 'Islem', 'Urun', 'EtiketTarihi', 'Kisi', 'Parti', 'Neden', 'Operator', 'Kaynak', 'IstekId', 'Bolge'];
const HAREKET_ALAN_SIRA = ['zaman', 'gun', 'id', 'islem', 'urun', 'tarih', 'kisi', 'parti', 'neden', 'operator', 'kaynak', 'istekId', 'bolge'];

function listeGetir(ss, g) {
  g = g || {};
  const kompakt = !!g.kompakt;
  const hareketGun = Number(g.hareketGun) || 0;
  const kesGun = hareketGun > 0 ? tarihBicimleJS(new Date(Date.now() - (hareketGun - 1) * 86400000), 'yyyy-MM-dd') : '';
  const bSh = sayfaSec(ss, ['BIDONLAR', 'Bidonlar'], BIDON_VARSAYILAN, true, ['BIDONID', 'DURUM']);
  const hSh = sayfaSec(ss, ['HAREKETLER', 'HAREKET', 'Hareketler'], HAREKET_VARSAYILAN, true, ['BIDONID', 'ISLEM']);
  const qSh = sayfaSec(ss, ['QR_BASIM', 'QRBASIM', 'QRBasim'], ['Zaman', 'Onek', 'Bas', 'Bit', 'Adet'], true);
  const uSh = sayfaSec(ss, ['URUNLER', 'Urunler'], ['Urun'], false);

  const bInfo = baslikHaritasi(bSh, BIDON_ESLESME, BIDON_ALAN_SIRA);
  const bm = bInfo.map;
  const bidonlar = [];
  const bLast = bSh.getLastRow();
  if (bLast > 1) {
    const rows = bSh.getRange(2, 1, bLast - 1, bInfo.cols).getValues();
    for (let i = 0; i < rows.length; i++) {
      const r = rows[i];
      const id = hucreStr(r[bm.id]).trim();
      if (!id) continue;
      bidonlar.push({
        id: id,
        urun: hucreStr(r[bm.urun]),
        tarih: hucreStr(r[bm.tarih], 'dd.MM.yyyy'),
        kisi: hucreStr(r[bm.kisi]),
        mense: hucreStr(r[bm.mense]),
        durum: hucreStr(r[bm.durum]) || 'SAHADA',
        giris: hucreStr(r[bm.giris], 'yyyy-MM-dd HH:mm:ss'),
        son: hucreStr(r[bm.son], 'yyyy-MM-dd HH:mm:ss'),
        bolge: bm.bolge < r.length ? hucreStr(r[bm.bolge]) : ''
      });
    }
  }

  const hInfo = baslikHaritasi(hSh, HAREKET_ESLESME, HAREKET_ALAN_SIRA);
  const hm = hInfo.map;
  const hareketler = [];
  const hLast = hSh.getLastRow();
  if (hLast > 1) {
    const hIlk = hareketGun > 0 ? Math.max(2, hLast - 3999) : 2;
    const rows = hSh.getRange(hIlk, 1, hLast - hIlk + 1, hInfo.cols).getValues();
    for (let i = 0; i < rows.length; i++) {
      const r = rows[i];
      const id = hucreStr(r[hm.id]).trim();
      if (!id) continue;
      const zamanStr = hucreStr(r[hm.zaman], 'yyyy-MM-dd HH:mm:ss');
      const gunStr = hucreStr(r[hm.gun], 'yyyy-MM-dd') || zamanStr.slice(0, 10);
      if (kesGun && gunStr < kesGun) continue;
      hareketler.push({
        zaman: zamanStr,
        gun: gunStr,
        id: id,
        islem: hucreStr(r[hm.islem]),
        urun: hucreStr(r[hm.urun]),
        tarih: hucreStr(r[hm.tarih], 'dd.MM.yyyy'),
        kisi: hucreStr(r[hm.kisi]),
        parti: hucreStr(r[hm.parti]),
        neden: hucreStr(r[hm.neden]),
        operator: hucreStr(r[hm.operator]),
        kaynak: hucreStr(r[hm.kaynak]),
        bolge: hm.bolge < r.length ? hucreStr(r[hm.bolge]) : ''
      });
    }
  }

  const sonNo = {};
  const araliklar = [];
  if (qSh && qSh.getLastRow() > 1) {
    const rows = qSh.getRange(2, 1, qSh.getLastRow() - 1, Math.min(5, qSh.getLastColumn())).getValues();
    for (let i = 0; i < rows.length; i++) {
      const onek = hucreStr(rows[i][1]).trim();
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
      const u = hucreStr(rows[i][0]).trim();
      if (u) urunler.push(u);
    }
  }

  const bidonlarK = kompakt ? bidonlar.map(function(b) { return [b.id, b.urun, b.tarih, b.kisi, b.mense, b.durum, b.giris, b.son, b.bolge]; }) : null;
  return { ok: true, bidonlar: kompakt ? [] : bidonlar, bidonlarK: bidonlarK, hareketler: hareketler, sonNo: sonNo, araliklar: araliklar, urunler: urunler };
}

function islemUygula(ss, g) {
  const tip = String(g.tip || '').trim().toUpperCase();
  const izinli = ['GIRIS', 'CIKIS', 'IADE', 'TASI', 'KULLANILDI'];
  if (izinli.indexOf(tip) === -1) {
    return { ok: false, hata: 'Geçersiz işlem tipi: ' + tip };
  }

  const kayitlar = Array.isArray(g.kayitlar) ? g.kayitlar : [];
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

  const bSh = sayfaSec(ss, ['BIDONLAR', 'Bidonlar'], BIDON_VARSAYILAN, true, ['BIDONID', 'DURUM']);
  const hSh = sayfaSec(ss, ['HAREKETLER', 'HAREKET', 'Hareketler'], HAREKET_VARSAYILAN, true, ['BIDONID', 'ISLEM']);

  const bInfo = baslikHaritasi(bSh, BIDON_ESLESME, BIDON_ALAN_SIRA);
  const bm = bInfo.map;
  const hInfo = baslikHaritasi(hSh, HAREKET_ESLESME, HAREKET_ALAN_SIRA);
  const hm = hInfo.map;

  // Son 600 satırda istekId tekrar kontrolü
  if (istekId && hSh.getLastRow() > 1 && hm.istekId < hSh.getLastColumn()) {
    const basSatir = Math.max(2, hSh.getLastRow() - 599);
    const eskiIdler = hSh.getRange(basSatir, hm.istekId + 1, hSh.getLastRow() - basSatir + 1, 1).getValues();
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

  const mevcutRows = [];
  const rowIndexMap = {};
  const bLast = bSh.getLastRow();
  if (bLast > 1) {
    const rawRows = bSh.getRange(2, 1, bLast - 1, bInfo.cols).getValues();
    for (let i = 0; i < rawRows.length; i++) {
      const r = rawRows[i];
      const id = hucreStr(r[bm.id]).trim();
      mevcutRows.push(r);
      if (id) rowIndexMap[id] = i;
    }
  }

  const gorulen = {};
  const atlanan = [];
  const degisenSet = {};
  const degisenIndeksler = [];
  const yeniBidonRows = [];
  const yeniHareketRows = [];
  let yeni = 0;
  let islenen = 0;

  const mevcutSeriSahibi = {};
  const grupMaksSira = {};
  for (let i = 0; i < mevcutRows.length; i++) {
    const mId = mevcutRows[i][bm.id];
    const mUrun = normAd(hucreStr(mevcutRows[i][bm.urun]));
    const mTarih = hucreStr(mevcutRows[i][bm.tarih], 'dd.MM.yyyy').trim();
    if (mTarih) {
      mevcutSeriSahibi[mUrun + '|' + mTarih] = mId;
      const sm = /^(\d{2}\.\d{2}\.\d{4})-(\d+)$/.exec(mTarih);
      if (sm) {
        const gk = mUrun + '|' + sm[1];
        const sNum = parseInt(sm[2], 10);
        if (!grupMaksSira[gk] || sNum > grupMaksSira[gk]) grupMaksSira[gk] = sNum;
      }
    }
  }

  for (let i = 0; i < kayitlar.length; i++) {
    const k = kayitlar[i] || {};
    const id = String(k.id || '').trim();
    if (!id || gorulen[id]) continue;
    gorulen[id] = true;

    const idx = rowIndexMap[id];
    const varMi = idx !== undefined;
    const b = varMi ? mevcutRows[idx] : null;
    const mevcutDurum = varMi ? (hucreStr(b[bm.durum]) || 'SAHADA') : '';
    const mevcutBolge = varMi ? hucreStr(b[bm.bolge]) : '';
    const yeniBolge = String(k.bolge || '').trim();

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

    let hamTarih = String(k.tarih || '').trim();
    const hamUrunNorm = normAd(String(k.urun || (varMi ? hucreStr(b[bm.urun]) : '')));
    const seriParca = /^(\d{2}\.\d{2}\.\d{4})(?:-(\d+))?$/.exec(hamTarih);
    if (tip === 'GIRIS' && seriParca) {
      const bazG = seriParca[1];
      const gk = hamUrunNorm + '|' + bazG;
      if (seriParca[2]) {
        const sahip = mevcutSeriSahibi[hamUrunNorm + '|' + hamTarih];
        if (sahip && sahip !== id) {
          let siraAday = Math.max(parseInt(seriParca[2], 10) + 1, (grupMaksSira[gk] || 0) + 1);
          while (mevcutSeriSahibi[hamUrunNorm + '|' + bazG + '-' + ('000' + siraAday).slice(-3)]) {
            siraAday++;
          }
          hamTarih = bazG + '-' + ('000' + siraAday).slice(-3);
        }
      }
      const sm2 = /^(\d{2}\.\d{2}\.\d{4})-(\d+)$/.exec(hamTarih);
      if (sm2) {
        const n2 = parseInt(sm2[2], 10);
        if (!grupMaksSira[gk] || n2 > grupMaksSira[gk]) grupMaksSira[gk] = n2;
      }
      mevcutSeriSahibi[hamUrunNorm + '|' + hamTarih] = id;
    }

    if (!varMi) {
      urun = String(k.urun || '');
      tarih = hamTarih;
      kisi = String(k.kisi || '');
      mense = String(k.mense || '');
      bolge = yeniBolge;
      const yeniSatir = new Array(bInfo.cols).fill('');
      yeniSatir[bm.id] = id;
      yeniSatir[bm.urun] = urun;
      yeniSatir[bm.tarih] = tarih;
      yeniSatir[bm.kisi] = kisi;
      yeniSatir[bm.mense] = mense;
      yeniSatir[bm.durum] = hedefDurum;
      yeniSatir[bm.giris] = z;
      yeniSatir[bm.son] = z;
      yeniSatir[bm.bolge] = bolge;
      yeniBidonRows.push(yeniSatir);
      yeni++;
    } else {
      while (b.length < bInfo.cols) b.push('');
      if (tip === 'GIRIS') {
        if (k.urun) b[bm.urun] = String(k.urun);
        if (hamTarih) b[bm.tarih] = hamTarih;
        if (k.kisi) b[bm.kisi] = String(k.kisi);
        if (k.mense) b[bm.mense] = String(k.mense);
      }
      b[bm.durum] = hedefDurum;
      b[bm.son] = z;
      if (yeniBolge && tip !== 'CIKIS' && tip !== 'KULLANILDI') {
        b[bm.bolge] = yeniBolge;
      }
      urun = hucreStr(b[bm.urun]);
      tarih = hucreStr(b[bm.tarih], 'dd.MM.yyyy');
      kisi = hucreStr(b[bm.kisi]);
      mense = hucreStr(b[bm.mense]);
      bolge = hucreStr(b[bm.bolge]);
      if (!degisenSet[idx]) {
        degisenSet[idx] = true;
        degisenIndeksler.push(idx);
      }
    }

    islenen++;
    const hSatir = new Array(hInfo.cols).fill('');
    hSatir[hm.zaman] = z;
    hSatir[hm.gun] = gun;
    hSatir[hm.id] = id;
    hSatir[hm.islem] = tip;
    hSatir[hm.urun] = urun;
    hSatir[hm.tarih] = tarih;
    hSatir[hm.kisi] = kisi;
    hSatir[hm.parti] = parti;
    hSatir[hm.neden] = neden;
    hSatir[hm.operator] = operator;
    hSatir[hm.kaynak] = String(k.kaynak || '');
    hSatir[hm.bolge] = bolge;
    hSatir[hm.istekId] = istekId;
    yeniHareketRows.push(hSatir);
  }

  // HIZLI YAZMA: Yalnızca değişen satırları (bitişik bloklar halinde) yaz; tüm 9.600 satırı baştan yazma!
  if (degisenIndeksler.length) {
    if (degisenIndeksler.length > 250) {
      bSh.getRange(2, 1, mevcutRows.length, bInfo.cols).setValues(mevcutRows);
    } else {
      degisenIndeksler.sort(function(a, b) { return a - b; });
      let blokBas = degisenIndeksler[0];
      let blokSatirlar = [mevcutRows[blokBas]];
      for (let j = 1; j < degisenIndeksler.length; j++) {
        const cur = degisenIndeksler[j];
        if (cur === blokBas + blokSatirlar.length) {
          blokSatirlar.push(mevcutRows[cur]);
        } else {
          bSh.getRange(blokBas + 2, 1, blokSatirlar.length, bInfo.cols).setValues(blokSatirlar);
          blokBas = cur;
          blokSatirlar = [mevcutRows[cur]];
        }
      }
      bSh.getRange(blokBas + 2, 1, blokSatirlar.length, bInfo.cols).setValues(blokSatirlar);
    }
  }
  if (yeniBidonRows.length) {
    bSh.getRange(bSh.getLastRow() + 1, 1, yeniBidonRows.length, bInfo.cols).setValues(yeniBidonRows);
  }
  if (yeniHareketRows.length) {
    hSh.getRange(hSh.getLastRow() + 1, 1, yeniHareketRows.length, hInfo.cols).setValues(yeniHareketRows);
  }

  const sonuc = { ok: true, islenen: islenen, yeni: yeni, atlanan: atlanan };
  if (istekId) {
    cache.put('REQ_' + istekId, JSON.stringify(sonuc), 21600);
  }
  return sonuc;
}

function qrBasimKaydet(ss, g) {
  const qSh = sayfaSec(ss, ['QR_BASIM', 'QRBASIM', 'QRBasim'], ['Zaman', 'Onek', 'Bas', 'Bit', 'Adet'], true);
  qSh.appendRow([simdiStr(), String(g.onek || ''), Number(g.bas) || 0, Number(g.bit) || 0, Number(g.adet) || 0]);
  return { ok: true };
}

function etiketOkuAI(b64, props, g) {
  const apiKey = (props.getProperty('ANTHROPIC_API_KEY') || '').trim();
  if (!apiKey) return { ok: false, hata: 'Sunucuda ANTHROPIC_API_KEY tanımlı değil.' };
  if (!b64) return { ok: false, hata: 'Fotoğraf boş geldi.' };
  g = g || {};
  const liste = function(a, n) { return (Array.isArray(a) ? a : []).map(String).filter(Boolean).slice(0, n).join(', '); };
  const prompt =
    'Yakamoz turşu tesisinde plastik bidon üzerindeki Türkçe etiketleri oku. İki tür etiket olabilir: ' +
    'KÜÇÜK etiket (ürün adı, tarih, kişi adı) ve BÜYÜK etiket (menşe/şehir). QR kodlu etiketi yok say.\n' +
    'Kurallar: Sadece fotoğrafta gerçekten görünen metni yaz; tahmin etme, görmediğin alanı boş bırak. ' +
    'Tarihi GG.AA.YYYY yaz (iki haneli yıl ise 20YY). Harfleri dikkatle ayır (İ/I, Ş/S, Ğ/G, Ü/U, Ö/O, Ç/C). ' +
    'Okuduğun metin aşağıdaki bilinen listelerden birine açıkça benziyorsa listedeki yazımı kullan; benzemiyorsa okuduğun gibi yaz.\n' +
    'Bilinen ürünler: ' + liste(g.urunler, 150) + '\n' +
    'Bilinen kişiler: ' + liste(g.kisiler, 60) + '\n' +
    'Bilinen menşeler: ' + liste(g.menseler, 100) + '\n' +
    'etiket: sadece küçük etiket okunduysa "kucuk", sadece büyük etiket okunduysa "buyuk", ikisi de ya da etiket okunmadıysa uygun olanı seç, hiç etiket yoksa "yok". ' +
    'guven: tüm alanlar net okunduysa "yuksek", herhangi biri belirsizse "dusuk".';
  const arac = {
    name: 'etiket_kaydet',
    description: 'Okunan bidon etiket bilgisini kaydet.',
    input_schema: {
      type: 'object',
      properties: {
        urun: { type: 'string' }, tarih: { type: 'string' }, kisi: { type: 'string' }, mense: { type: 'string' },
        etiket: { type: 'string', enum: ['kucuk', 'buyuk', 'yok'] },
        guven: { type: 'string', enum: ['yuksek', 'dusuk'] }
      },
      required: ['urun', 'tarih', 'kisi', 'mense', 'etiket', 'guven']
    }
  };
  const sor = function(model) {
    const resp = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      headers: { 'x-api-key': apiKey, 'anthropic-version': '2023-06-01' },
      payload: JSON.stringify({
        model: model, max_tokens: 300, temperature: 0,
        tools: [arac], tool_choice: { type: 'tool', name: 'etiket_kaydet' },
        messages: [{ role: 'user', content: [
          { type: 'image', source: { type: 'base64', media_type: 'image/jpeg', data: String(b64) } },
          { type: 'text', text: prompt }
        ] }]
      })
    });
    const code = resp.getResponseCode();
    let data = {};
    try { data = JSON.parse(resp.getContentText() || '{}'); } catch (e) {}
    if (code < 200 || code >= 300) return { hata: (data.error && data.error.message) || ('AI API hatası: ' + code) };
    const blok = (data.content || []).filter(function(c) { return c.type === 'tool_use'; })[0];
    if (!blok || !blok.input) return { hata: 'Etiket okunamadı, tekrar dene.' };
    return { veri: etiketDogrula(blok.input) };
  };
  const yeterli = function(v) { return v.etiket === 'yok' || (v.guven === 'yuksek' && v.urun && v.tarih); };
  // Hızlı model önce; belirsizse güçlü modele yükselt. Hızlı model hata verirse doğrudan güçlüye geç.
  let r = sor(AI_MODEL_HIZLI);
  if (r.hata || !yeterli(r.veri)) {
    const r2 = sor(AI_MODEL_GUCLU);
    if (!r2.hata) r = r2;
  }
  return r.hata ? { ok: false, hata: r.hata } : { ok: true, veri: r.veri };
}

function etiketDogrula(v) {
  const s = function(x) { return String(x == null ? '' : x).trim(); };
  const o = { urun: s(v.urun), tarih: s(v.tarih), kisi: s(v.kisi), mense: s(v.mense), etiket: v.etiket || 'yok', guven: v.guven || 'dusuk' };
  const m = /^(\d{1,2})[.\/\-](\d{1,2})[.\/\-](\d{2}|\d{4})$/.exec(o.tarih);
  if (m) {
    const yil = m[3].length === 2 ? 2000 + Number(m[3]) : Number(m[3]);
    const ay = Number(m[2]), gun = Number(m[1]);
    const bu = new Date().getFullYear();
    if (ay >= 1 && ay <= 12 && gun >= 1 && gun <= 31 && yil >= bu - 3 && yil <= bu + 1) {
      o.tarih = ('0' + gun).slice(-2) + '.' + ('0' + ay).slice(-2) + '.' + yil;
    } else { o.guven = 'dusuk'; }
  } else if (o.tarih) { o.guven = 'dusuk'; }
  if (o.etiket !== 'yok' && (!o.urun || !o.tarih)) o.guven = 'dusuk';
  return o;
}

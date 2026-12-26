const TIMEZONE = 'Europe/Istanbul';

const GROUP_DEFAULT_DAYS = {
  'Taze Et & Tavuk': 4,
  'Hamur İşleri & Ekmek': 5,
  'Sebze': 6,
  'Meyve': 8,
  'Süt & Süt Ürünleri': 14,
  'Şarküteri & İşlenmiş Et': 25,
  'Yumurta & Kahvaltılık': 30,
  'Atıştırmalık & Kuruyemiş': 150,
  'İçecekler, Çay & Kahve': 270,
  'Temel Gıda & Bakliyat': 365,
  'Temizlik & Kağıt Ürünleri': 730
};

// BİRİM BAZLI SORUMLU ONAY SINIRLARI (SINIR MİKTARLARI DAHİL >= 2 SORUMLU ONAYI GEREKİR)
const APPROVAL_THRESHOLDS = {
  'adet': 100,
  'paket': 100,
  'kg': 20,
  'kilogram': 20,
  'litre': 50,
  'lt': 50,
  'koli': 10,
  'kutu': 20,
  'rulo': 20
};

function checkRequiresApprovalByUnit(birim, qty) {
  const cleanUnit = String(birim || '').trim().toLowerCase();
  const limit = APPROVAL_THRESHOLDS[cleanUnit];
  if (limit === undefined) {
    return false;
  }
  return Number(qty) >= limit;
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Depo WMS - Akıllı Market & Depo Sistemi')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function getNowTR() {
  return Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
}

function getTodayDateStrTR() {
  return Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd');
}

function addDaysToTodayStr(days) {
  const d = new Date();
  d.setDate(d.getDate() + Number(days || 30));
  return Utilities.formatDate(d, TIMEZONE, 'yyyy-MM-dd');
}

function parseDateOnlyTR(val) {
  if (!val) return null;
  if (val instanceof Date) {
    return new Date(val.getFullYear(), val.getMonth(), val.getDate());
  }
  const str = String(val).trim().substring(0, 10);
  const parts = str.split('-');
  if (parts.length === 3) {
    return new Date(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2]));
  }
  const d = new Date(val);
  return isNaN(d.getTime()) ? null : new Date(d.getFullYear(), d.getMonth(), d.getDate());
}

function resolveProductShelfLife(prod) {
  if (prod && Number(prod.StokSuresiGun) > 0) {
    return Number(prod.StokSuresiGun);
  }
  if (prod && prod.UrunGrubu && GROUP_DEFAULT_DAYS[prod.UrunGrubu]) {
    return GROUP_DEFAULT_DAYS[prod.UrunGrubu];
  }
  return 30;
}

function formatProductLabelWithCode(prod, fallbackId) {
  if (!prod) return fallbackId || '-';
  const kod = prod.UrunKodu ? `[${prod.UrunKodu}] ` : '';
  const ad = prod.UrunAdi || fallbackId || 'Bilinmeyen Ürün';
  return `${kod}${ad}`;
}

function ensureSystemSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let notifSheet = ss.getSheetByName('Notifications');
  if (!notifSheet) {
    notifSheet = ss.insertSheet('Notifications');
    notifSheet.appendRow([
      'NotificationID', 'TarihSaat', 'BildirimTuru', 'Baslik',
      'Mesaj', 'ProductID', 'WarehouseID', 'OkunduMu', 'OlusturanUserID'
    ]);
    notifSheet.getRange(1, 1, 1, 9).setFontWeight('bold').setBackground('#0f172a').setFontColor('#ffffff');
  }

  let approvalSheet = ss.getSheetByName('PendingApprovals');
  if (!approvalSheet) {
    approvalSheet = ss.insertSheet('PendingApprovals');
    approvalSheet.appendRow([
      'ApprovalID', 'TarihSaat', 'IslemTuru', 'ProductID', 'KaynakDepoID',
      'HedefDepoID', 'Miktar', 'Aciklama', 'TalepEdenUserID', 'TalepEdenAdSoyad',
      'Durum', 'Onay1UserID', 'Onay1AdSoyad', 'Onay2UserID', 'Onay2AdSoyad', 'IslemToken'
    ]);
    approvalSheet.getRange(1, 1, 1, 16).setFontWeight('bold').setBackground('#1e293b').setFontColor('#ffffff');
  }

  // AKTİF OTURUMLAR SAYFASI (EŞZAMANLI GİRİŞ ENGELİ İÇİN)
  let sessionSheet = ss.getSheetByName('ActiveSessions');
  if (!sessionSheet) {
    sessionSheet = ss.insertSheet('ActiveSessions');
    sessionSheet.appendRow(['UserID', 'AdSoyad', 'GirisZamani', 'SessionToken']);
    sessionSheet.getRange(1, 1, 1, 4).setFontWeight('bold').setBackground('#0f172a').setFontColor('#ffffff');
  }

  // YARDIM DEPOSU OTOMATİK KONTROL & EKLEME
  const whSheet = ss.getSheetByName('Warehouses');
  if (whSheet) {
    const whData = whSheet.getDataRange().getValues();
    const hasYardimDepo = whData.slice(1).some(r =>
      String(r[0]).trim().toUpperCase() === 'DEP-YARDIM' ||
      String(r[1]).trim().toLowerCase().includes('yardım deposu')
    );
    if (!hasYardimDepo) {
      whSheet.appendRow([
        'DEP-YARDIM',
        'Yardım Deposu',
        'YRD-01',
        'Son kullanma tarihine 1 gün kalan ürünlerin sosyal yardım / ihtiyaç sahipleri için ayrıldığı özel depo.'
      ]);
    }
  }

  return { notifSheet, approvalSheet, sessionSheet };
}

function getSheetData(sheetName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const rows = [];
  for (let i = 1; i < data.length; i++) {
    let obj = { _rowIndex: i + 1 };
    headers.forEach((h, idx) => obj[h] = data[i][idx]);
    rows.push(obj);
  }
  return { sheet, headers, rows };
}

// STOK SÜRESİNE 3 GÜN VEYA DAHA AZ KALANLAR + 1 GÜN KALA YARDIM DEPOSU BİLDİRİMİ
function checkAndNotifyExpiringStocks() {
  const products = getSheetData('Products').rows;
  const stocks = getSheetData('Stock').rows;
  const { notifSheet } = ensureSystemSheets();
  const existingNotifs = getSheetData('Notifications').rows;

  const todayStr = getTodayDateStrTR();
  const todayDate = parseDateOnlyTR(todayStr);
  if (!todayDate) return 0;

  let createdCount = 0;

  stocks.forEach(s => {
    const qty = Number(s.MevcutMiktar) || 0;
    if (qty <= 0 || !s.SonKullanmaTarihi) return;

    const sktDate = parseDateOnlyTR(s.SonKullanmaTarihi);
    if (!sktDate) return;

    const diffMs = sktDate.getTime() - todayDate.getTime();
    const kalanGun = Math.round(diffMs / (1000 * 60 * 60 * 24));

    const prod = products.find(p => p.ProductID === s.ProductID) || {};
    const urunEtiket = formatProductLabelWithCode(prod, s.ProductID);
    const grupAdi = prod.UrunGrubu || 'Genel';
    const rafOmru = resolveProductShelfLife(prod);
    const birim = prod.OlcuBirimi || 'Adet';
    const sktFormatted = Utilities.formatDate(sktDate, TIMEZONE, 'dd.MM.yyyy');

    // 1. SKT'SİNE 1 GÜN KALAN ÜRÜNLER -> YARDIM DEPOSU BİLDİRİMİ (TÜM ÇALIŞANLARA GİDER)
    if (kalanGun === 1 && String(s.WarehouseID).trim().toUpperCase() !== 'DEP-YARDIM') {
      const alreadyYardimNotifiedToday = existingNotifs.some(n => {
        const nDateStr = (n.TarihSaat instanceof Date)
          ? Utilities.formatDate(n.TarihSaat, TIMEZONE, 'yyyy-MM-dd')
          : String(n.TarihSaat || '').substring(0, 10);
        return n.BildirimTuru === 'YARDIM_DEPOSU_UYARI' &&
               String(n.ProductID) === String(s.ProductID) &&
               String(n.WarehouseID) === String(s.WarehouseID) &&
               nDateStr === todayStr;
      });

      if (!alreadyYardimNotifiedToday) {
        createNotification(
          notifSheet,
          'YARDIM_DEPOSU_UYARI',
          `YARDIM DEPOSUNA GÖNDERİM (1 Gün Kaldı): ${urunEtiket}`,
          `[${grupAdi}] ${s.WarehouseID} deposundaki ${urunEtiket} (${qty} ${birim}) ürününün son kullanma tarihine 1 GÜN KALDI (${sktFormatted}). Lütfen bu ürünü vakit kaybetmeden "Yardım Deposu (DEP-YARDIM)"na transfer edin!`,
          s.ProductID,
          s.WarehouseID,
          'Sistem (Yardım Deposu Uyarısı)'
        );
        createdCount++;
      }
    }

    // 2. GENEL SKT UYARISI (3 GÜN VEYA DAHA AZ) -> SORUMLULARA GİDER
    if (kalanGun <= 3) {
      const alreadyNotifiedToday = existingNotifs.some(n => {
        const nDateStr = (n.TarihSaat instanceof Date)
          ? Utilities.formatDate(n.TarihSaat, TIMEZONE, 'yyyy-MM-dd')
          : String(n.TarihSaat || '').substring(0, 10);
        return n.BildirimTuru === 'STOK_SURESI_UYARI' &&
               String(n.ProductID) === String(s.ProductID) &&
               String(n.WarehouseID) === String(s.WarehouseID) &&
               nDateStr === todayStr;
      });

      if (!alreadyNotifiedToday) {
        let baslik = '';
        let mesaj = '';
        if (kalanGun < 0) {
          baslik = `SÜRESİ DOLDU (${Math.abs(kalanGun)} Gün Geçti): ${urunEtiket}`;
          mesaj = `[${grupAdi}] ${s.WarehouseID} deposundaki ${urunEtiket} (${qty} ${birim}) ürününün ${rafOmru} günlük stok süresi dolmuştur! SKT: ${sktFormatted}.`;
        } else if (kalanGun === 0) {
          baslik = `SON GÜN UYARISI (Bugün Doluyor): ${urunEtiket}`;
          mesaj = `[${grupAdi}] ${s.WarehouseID} deposundaki ${urunEtiket} (${qty} ${birim}) ürününün ${rafOmru} günlük stok süresi BUGÜN (${sktFormatted}) doluyor!`;
        } else {
          baslik = `Stok Süresi Uyarısı (${kalanGun} Gün Kaldı): ${urunEtiket}`;
          mesaj = `[${grupAdi}] ${s.WarehouseID} deposundaki ${urunEtiket} (${qty} ${birim}) ürününün ${rafOmru} günlük stok süresine ${kalanGun} gün kaldı! SKT: ${sktFormatted}.`;
        }

        createNotification(
          notifSheet,
          'STOK_SURESI_UYARI',
          baslik,
          mesaj,
          s.ProductID,
          s.WarehouseID,
          'Sistem (Otomatik SKT Kontrolü)'
        );
        createdCount++;
      }
    }
  });

  return createdCount;
}

// 1. USER ID İLE GİRİŞ (AYNI ANDA TEK OTURUM KONTROLÜ)
function loginUser(userIdInput, password) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
  } catch (e) {
    return { success: false, message: 'Sistem şu an yoğun, lütfen tekrar deneyin.' };
  }

  try {
    const users = getSheetData('Users').rows;
    const cleanId = String(userIdInput || '').trim();
    const cleanPass = String(password || '').trim();

    if (!cleanId || !cleanPass) {
      return { success: false, message: 'Lütfen User ID ve şifrenizi girin!' };
    }

    const user = users.find(u =>
      String(u.UserID).trim() === cleanId &&
      String(u.Sifre).trim() === cleanPass
    );

    if (!user) {
      return { success: false, message: 'User ID veya şifre hatalı!' };
    }
    if (user.AktifMi !== true && String(user.AktifMi).toUpperCase() !== 'TRUE') {
      return { success: false, message: 'Bu kullanıcı hesabı pasif durumdadır.' };
    }

    // EŞZAMANLI OTURUM KONTROLÜ
    const { sessionSheet } = ensureSystemSheets();
    const sessionData = getSheetData('ActiveSessions');
    const existingSession = sessionData.rows.find(s => String(s.UserID).trim() === cleanId);

    if (existingSession) {
      return {
        success: false,
        message: `Bu User ID (${cleanId}) ile şu an açık bir oturum bulunmaktadır! Önce mevcut oturumdan çıkış yapılmalıdır.`
      };
    }

    const sessionToken = 'SES-' + Date.now() + '-' + Math.random().toString(36).substr(2, 8);
    sessionSheet.appendRow([cleanId, user.AdSoyad, "'" + getNowTR(), sessionToken]);

    return {
      success: true,
      user: {
        userId: cleanId,
        kullaniciAdi: user.KullaniciAdi,
        adSoyad: user.AdSoyad,
        rol: String(user.Rol).trim(),
        sessionToken: sessionToken
      }
    };
  } finally {
    lock.releaseLock();
  }
}

// 1A. ÇIKIŞ İŞLEMİ (AKTİF OTURUMU TEMİZLER)
function logoutUser(userIdInput, sessionToken) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
  } catch (e) {
    return { success: false, message: 'Çıkış işlemi sırasında sistem yoğunluğu oluştu.' };
  }

  try {
    ensureSystemSheets();
    const sessionData = getSheetData('ActiveSessions');
    const cleanId = String(userIdInput || '').trim();
    const cleanToken = String(sessionToken || '').trim();

    const rowsToDelete = sessionData.rows
      .filter(s =>
        String(s.UserID).trim() === cleanId &&
        (!cleanToken || String(s.SessionToken).trim() === cleanToken)
      )
      .sort((a, b) => b._rowIndex - a._rowIndex);

    rowsToDelete.forEach(r => sessionData.sheet.deleteRow(r._rowIndex));

    return { success: true };
  } finally {
    lock.releaseLock();
  }
}

// 1B. ŞİFREMİ UNUTTUM - TC KİMLİK DOĞRULAMA
function verifyTcKimlik(tcInput) {
  const cleanTc = String(tcInput || '').trim();
  if (!/^\d{11}$/.test(cleanTc)) {
    return { success: false, message: 'Lütfen 11 haneli geçerli bir TC Kimlik Numarası girin!' };
  }

  const users = getSheetData('Users').rows;
  const user = users.find(u => String(u.TCKimlikNo || '').trim() === cleanTc);

  if (!user) {
    return { success: false, message: 'Girilen TC Kimlik Numarasına ait çalışan kaydı bulunamadı!' };
  }
  if (user.AktifMi !== true && String(user.AktifMi).toUpperCase() !== 'TRUE') {
    return { success: false, message: 'Bu hesap pasif durumdadır, şifre sıfırlanamaz.' };
  }

  return {
    success: true,
    userId: String(user.UserID).trim(),
    adSoyad: user.AdSoyad,
    rol: String(user.Rol).trim()
  };
}

// 1C. ŞİFREMİ UNUTTUM - YENİ ŞİFRE KAYDETME, AÇIK OTURUMU DÜŞÜRME & SORUMLULARA BİLDİRİM
function resetPasswordWithTc(tcInput, newPassword) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
  } catch (e) {
    return { success: false, message: 'Sistem yoğun, lütfen tekrar deneyin.' };
  }

  try {
    const cleanTc = String(tcInput || '').trim();
    const cleanNewPass = String(newPassword || '').trim();

    if (!cleanNewPass || cleanNewPass.length < 4) {
      return { success: false, message: 'Yeni şifre en az 4 karakter olmalıdır!' };
    }

    const userData = getSheetData('Users');
    const tcColIndex = userData.headers.indexOf('TCKimlikNo');
    const passColIndex = userData.headers.indexOf('Sifre');

    if (tcColIndex === -1 || passColIndex === -1) {
      return { success: false, message: 'Users tablosunda TCKimlikNo veya Sifre sütunu eksik!' };
    }

    const targetUser = userData.rows.find(u => String(u.TCKimlikNo || '').trim() === cleanTc);
    if (!targetUser) {
      return { success: false, message: 'TC Kimlik Numarası doğrulanamadı!' };
    }

    userData.sheet.getRange(targetUser._rowIndex, passColIndex + 1).setValue(cleanNewPass);

    // Şifre yenilendiğinde ActiveSessions sayfasındaki açık oturumları düşür
    const { notifSheet, sessionSheet } = ensureSystemSheets();
    const targetUserId = String(targetUser.UserID).trim();
    if (sessionSheet && sessionSheet.getLastRow() > 1) {
      const sessionData = getSheetData('ActiveSessions');
      const rowsToDelete = sessionData.rows
        .filter(s => String(s.UserID).trim() === targetUserId)
        .sort((a, b) => b._rowIndex - a._rowIndex);
      rowsToDelete.forEach(r => sessionData.sheet.deleteRow(r._rowIndex));
    }

    const sorumlular = userData.rows.filter(u => String(u.Rol).trim() === 'Sorumlu');
    const sorumluListStr = sorumlular.map(s => `${s.AdSoyad} (${s.UserID})`).join(', ');

    createNotification(
      notifSheet,
      'SIFRE_SIFIRLAMA',
      `Şifre Değişikliği: ${targetUser.AdSoyad}`,
      `${targetUser.AdSoyad} (ID: ${targetUser.UserID} - ${targetUser.Rol}) TC Kimlik doğrulaması ile yeni şifre oluşturdu ve varsa açık oturumu sonlandırıldı. Bilgilendirilen Sorumlular: ${sorumluListStr}.`,
      '',
      '',
      `${targetUser.UserID} (${targetUser.AdSoyad})`
    );

    return {
      success: true,
      message: `Sayın ${targetUser.AdSoyad}, yeni şifreniz oluşturuldu, varsa aktif oturumunuz kapatıldı ve tüm sorumlulara bildirim gönderildi. User ID (${targetUser.UserID}) ile giriş yapabilirsiniz.`
    };
  } finally {
    lock.releaseLock();
  }
}

// 2. DASHBOARD VERİLERİNİ ÇEKME
function getDashboardData(userRol) {
  ensureSystemSheets();
  checkAndNotifyExpiringStocks();

  const products = getSheetData('Products').rows;
  const warehouses = getSheetData('Warehouses').rows;
  const stocks = getSheetData('Stock').rows;
  const transactions = getSheetData('StockTransactions').rows;
  const users = getSheetData('Users').rows;

  const todayDate = parseDateOnlyTR(getTodayDateStrTR());

  const stockList = stocks.map(s => {
    const prod = products.find(p => p.ProductID === s.ProductID) || {};
    const wh = warehouses.find(w => w.WarehouseID === s.WarehouseID) || {};
    const miktar = Number(s.MevcutMiktar) || 0;
    const kritik = Number(prod.KritikStokEsigi) || 0;
    const stokSuresiGun = resolveProductShelfLife(prod);

    let sonGuncellemeStr = s.SonGuncelleme || '';
    if (s.SonGuncelleme instanceof Date) {
      sonGuncellemeStr = Utilities.formatDate(s.SonGuncelleme, TIMEZONE, 'dd.MM.yyyy HH:mm');
    }

    let sktStr = '-';
    let kalanGun = null;
    let suresiYaklasanMi = false;

    if (s.SonKullanmaTarihi) {
      const sktDate = parseDateOnlyTR(s.SonKullanmaTarihi);
      if (sktDate && todayDate) {
        sktStr = Utilities.formatDate(sktDate, TIMEZONE, 'dd.MM.yyyy');
        kalanGun = Math.round((sktDate.getTime() - todayDate.getTime()) / (1000 * 60 * 60 * 24));
        if (miktar > 0 && kalanGun <= 3) {
          suresiYaklasanMi = true;
        }
      }
    }

    return {
      stockId: s.StockID,
      productId: s.ProductID,
      urunKodu: prod.UrunKodu || '-',
      urunAdi: prod.UrunAdi || 'Bilinmeyen Ürün',
      urunGrubu: prod.UrunGrubu || 'Genel',
      olcuBirimi: prod.OlcuBirimi || '',
      stokSuresiGun: stokSuresiGun,
      warehouseId: s.WarehouseID,
      depoAdi: wh.DepoAdi || '-',
      rafKodu: wh.RafKodu || '-',
      mevcutMiktar: miktar,
      kritikEsik: kritik,
      kritikMi: miktar < kritik,
      sonKullanmaTarihi: sktStr,
      kalanGun: kalanGun,
      suresiYaklasanMi: suresiYaklasanMi,
      sonGuncelleme: String(sonGuncellemeStr)
    };
  });

  const recentTx = transactions.slice(-30).reverse().map(t => {
    const prod = products.find(p => p.ProductID === t.ProductID) || {};
    const usr = users.find(u => String(u.UserID).trim() === String(t.UserID).trim());
    let tarihStr = t.TarihSaat;
    if (t.TarihSaat instanceof Date) {
      tarihStr = Utilities.formatDate(t.TarihSaat, TIMEZONE, 'dd.MM.yyyy HH:mm');
    }
    return {
      id: t.TransactionID,
      tarih: String(tarihStr),
      tur: t.IslemTuru,
      urun: formatProductLabelWithCode(prod, t.ProductID),
      urunKodu: prod.UrunKodu || '',
      kaynak: t.KaynakDepoID || '-',
      hedef: t.HedefDepoID || '-',
      miktar: t.Miktar,
      birim: prod.OlcuBirimi || '',
      kullanici: usr ? `${t.UserID} (${usr.AdSoyad})` : t.UserID,
      aciklama: t.Aciklama
    };
  });

  const notifData = getSheetData('Notifications').rows;
  const visibleNotifRows = (userRol === 'Sorumlu')
    ? notifData
    : notifData.filter(n => n.BildirimTuru === 'YARDIM_DEPOSU_UYARI');

  const notifications = visibleNotifRows.slice(-50).reverse().map(n => {
    const prod = products.find(p => String(p.ProductID) === String(n.ProductID)) || null;
    let tStr = n.TarihSaat;
    if (n.TarihSaat instanceof Date) {
      tStr = Utilities.formatDate(n.TarihSaat, TIMEZONE, 'dd.MM.yyyy HH:mm');
    }
    return {
      rowIndex: n._rowIndex,
      id: n.NotificationID,
      tarih: String(tStr),
      tur: n.BildirimTuru,
      baslik: n.Baslik,
      mesaj: n.Mesaj,
      productId: n.ProductID || '',
      urunKodu: prod ? (prod.UrunKodu || '') : '',
      urunAdi: prod ? (prod.UrunAdi || '') : '',
      warehouseId: n.WarehouseID || '',
      okunduMu: n.OkunduMu === true || String(n.OkunduMu).toUpperCase() === 'TRUE',
      olusturan: n.OlusturanUserID
    };
  });

  let pendingApprovals = [];
  if (userRol === 'Sorumlu') {
    const appData = getSheetData('PendingApprovals').rows;
    pendingApprovals = appData.slice(-25).reverse().map(a => {
      const prod = products.find(p => p.ProductID === a.ProductID) || {};
      let tStr = a.TarihSaat;
      if (a.TarihSaat instanceof Date) {
        tStr = Utilities.formatDate(a.TarihSaat, TIMEZONE, 'dd.MM.yyyy HH:mm');
      }
      const onaySayisi = (a.Onay1UserID ? 1 : 0) + (a.Onay2UserID ? 1 : 0);
      return {
        approvalId: a.ApprovalID,
        tarih: String(tStr),
        islemTuru: a.IslemTuru,
        productId: a.ProductID,
        urunKodu: prod.UrunKodu || '',
        urunAdi: formatProductLabelWithCode(prod, a.ProductID),
        olcuBirimi: prod.OlcuBirimi || '',
        kaynakDepoId: a.KaynakDepoID || '-',
        hedefDepoId: a.HedefDepoID || '-',
        miktar: a.Miktar,
        aciklama: a.Aciklama,
        talepEden: `${a.TalepEdenUserID} (${a.TalepEdenAdSoyad})`,
        durum: a.Durum,
        onaySayisi: onaySayisi,
        onay1UserId: String(a.Onay1UserID || ''),
        onay1AdSoyad: a.Onay1AdSoyad || '',
        onay2UserId: String(a.Onay2UserID || ''),
        onay2AdSoyad: a.Onay2AdSoyad || ''
      };
    });
  }

  // ÜRÜN KODUNA GÖRE ARTAN DOĞAL SIRALAMA (Örn: MKT-2 -> MKT-10)
  const sortByUrunKodu = (a, b) =>
    String(a.UrunKodu || a.urunKodu || '').localeCompare(
      String(b.UrunKodu || b.urunKodu || ''),
      'tr',
      { numeric: true, sensitivity: 'base' }
    );

  products.sort(sortByUrunKodu);
  stockList.sort(sortByUrunKodu);

  return {
    products,
    warehouses,
    stockList,
    recentTx,
    notifications,
    pendingApprovals,
    groupDefaults: GROUP_DEFAULT_DAYS,
    serverTimeTR: Utilities.formatDate(new Date(), TIMEZONE, 'dd.MM.yyyy HH:mm')
  };
}

function createNotification(notifSheet, tur, baslik, mesaj, productId, warehouseId, userId) {
  const lastRow = notifSheet.getLastRow();
  const newId = 'NTF-' + String(lastRow).padStart(3, '0');
  const nowStr = getNowTR();
  notifSheet.appendRow([
    newId, "'" + nowStr, tur, baslik, mesaj,
    productId || '', warehouseId || '', false, String(userId)
  ]);
}

function markAllNotificationsRead(userRol) {
  const notifData = getSheetData('Notifications');
  notifData.rows.forEach(r => {
    const canMark = (userRol === 'Sorumlu') || (r.BildirimTuru === 'YARDIM_DEPOSU_UYARI');
    if (canMark && r.OkunduMu !== true && String(r.OkunduMu).toUpperCase() !== 'TRUE') {
      notifData.sheet.getRange(r._rowIndex, 8).setValue(true);
    }
  });
  return { success: true };
}

// 3. STOK HAREKETİ & BİRİM BAZLI ÇİFT SORUMLU ONAYI
function processStockTransaction(payload) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
  } catch (e) {
    return { success: false, message: 'Sistem şu an yoğun, lütfen tekrar deneyin.' };
  }

  try {
    const { islemTuru, productId, kaynakDepoId, hedefDepoId, miktar, ozelSkt, aciklama, userId, userAdSoyad, userRol, islemToken } = payload;
    const qty = Number(miktar);

    if (isNaN(qty) || (islemTuru !== 'SAYIM_DUZELTME' && qty <= 0) || (islemTuru === 'SAYIM_DUZELTME' && qty < 0)) {
      return { success: false, message: 'Geçersiz miktar girişi! Miktar sıfırdan büyük olmalıdır.' };
    }

    if (islemTuru === 'SAYIM_DUZELTME' && userRol !== 'Sorumlu') {
      return { success: false, message: 'Yetkisiz işlem! Sayım düzeltme yalnızca Depo Sorumlusu tarafından yapılabilir.' };
    }

    if (islemTuru === 'TRANSFER' && kaynakDepoId === hedefDepoId) {
      return { success: false, message: 'Kaynak depo ile hedef depo aynı olamaz!' };
    }

    const txData = getSheetData('StockTransactions');
    if (txData.rows.some(r => r.IslemToken === islemToken)) {
      return { success: false, message: 'Bu işlem zaten kaydedildi (Çift gönderim engellendi).' };
    }

    const prodData = getSheetData('Products');
    const targetProd = prodData.rows.find(p => p.ProductID === productId);
    if (!targetProd) {
      return { success: false, message: 'Seçilen ürün bulunamadı!' };
    }

    if (islemTuru === 'CIKIS' || islemTuru === 'TRANSFER') {
      const stockRows = getSheetData('Stock').rows;
      const sourceRow = stockRows.find(s => s.ProductID === productId && s.WarehouseID === kaynakDepoId);
      const mevcut = sourceRow ? Number(sourceRow.MevcutMiktar) : 0;
      if (mevcut < qty) {
        return { success: false, message: `Yetersiz stok! Mevcut miktar: ${mevcut} ${targetProd.OlcuBirimi}` };
      }
    }

    const needsApproval = checkRequiresApprovalByUnit(targetProd.OlcuBirimi, qty);

    if ((islemTuru === 'GIRIS' || islemTuru === 'CIKIS') && needsApproval) {
      const { notifSheet, approvalSheet } = ensureSystemSheets();
      const existingApprovals = getSheetData('PendingApprovals').rows;

      if (existingApprovals.some(a => a.IslemToken === islemToken)) {
        return { success: false, message: 'Bu onay talebi zaten oluşturuldu.' };
      }

      const newAppId = 'ONAY-' + String(existingApprovals.length + 1).padStart(3, '0');
      const nowStr = getNowTR();
      const yon = islemTuru === 'GIRIS' ? 'Stok Girişi' : 'Stok Çıkışı';
      const depoId = islemTuru === 'GIRIS' ? hedefDepoId : kaynakDepoId;
      const urunEtiket = formatProductLabelWithCode(targetProd, productId);

      approvalSheet.appendRow([
        newAppId, "'" + nowStr, islemTuru, productId,
        kaynakDepoId || '', hedefDepoId || '', qty, aciklama || '-',
        String(userId), userAdSoyad || '', 'BEKLIYOR',
        '', '', '', '', islemToken
      ]);

      createNotification(
        notifSheet,
        'ONAY_BEKLIYOR',
        `2 Sorumlu Onayı Gerekli (${newAppId}): ${urunEtiket}`,
        `${userAdSoyad} (ID: ${userId}), ${depoId} deposu için ${urunEtiket} ürününde ${qty} ${targetProd.OlcuBirimi} ${yon.toLowerCase()} talebi oluşturdu. İşlemin gerçekleşmesi için 2 sorumlunun onayı bekleniyor.`,
        productId,
        depoId,
        `${userId} (${userAdSoyad})`
      );

      return {
        success: true,
        requiresApproval: true,
        approvalId: newAppId,
        message: `ONAY GEREKLİ (${newAppId}): ${urunEtiket} için ${qty} ${targetProd.OlcuBirimi} miktarındaki ${yon.toLowerCase()} işlemi onay sınırında/üzerinde olduğu için beklemeye alındı. 2 Sorumlu onayı tamamlandığında stok güncellenecektir.`
      };
    }

    return executeStockUpdate({
      islemTuru, productId, targetProd, kaynakDepoId, hedefDepoId,
      qty, ozelSkt, aciklama, userId, userAdSoyad, islemToken
    });
  } finally {
    lock.releaseLock();
  }
}

function executeStockUpdate(params) {
  const { islemTuru, productId, targetProd, kaynakDepoId, hedefDepoId, qty, ozelSkt, aciklama, userId, userAdSoyad, islemToken } = params;
  const stockData = getSheetData('Stock');
  const txData = getSheetData('StockTransactions');
  const { notifSheet } = ensureSystemSheets();
  const nowStr = getNowTR();
  const todayStr = getTodayDateStrTR();
  const newTxId = 'TRX-' + String(txData.rows.length + 1).padStart(3, '0');

  const rafOmruGun = resolveProductShelfLife(targetProd);
  const hesaplananSkt = (ozelSkt && String(ozelSkt).trim()) ? String(ozelSkt).trim() : addDaysToTodayStr(rafOmruGun);
  const urunEtiket = formatProductLabelWithCode(targetProd, productId);

  let oncekiStok = 0;
  let yeniStok = 0;
  let kontrolDepoId = hedefDepoId;

  const findStockRow = (pId, wId) => stockData.rows.find(s => s.ProductID === pId && s.WarehouseID === wId);
  const hasSktCols = stockData.headers.indexOf('SonKullanmaTarihi') !== -1;

  if (islemTuru === 'GIRIS') {
    const targetRow = stockData.rows.find(s => {
      if (s.ProductID !== productId || s.WarehouseID !== hedefDepoId) return false;
      if (!hasSktCols) return true;
      const existingSktDate = parseDateOnlyTR(s.SonKullanmaTarihi);
      const existingSktStr = existingSktDate
        ? Utilities.formatDate(existingSktDate, TIMEZONE, 'yyyy-MM-dd')
        : '';
      return existingSktStr === hesaplananSkt;
    });

    if (targetRow) {
      oncekiStok = Number(targetRow.MevcutMiktar);
      yeniStok = oncekiStok + qty;
      stockData.sheet.getRange(targetRow._rowIndex, 4).setValue(yeniStok);
      stockData.sheet.getRange(targetRow._rowIndex, 5).setValue("'" + nowStr);
    } else {
      oncekiStok = 0;
      yeniStok = qty;
      const newStockId = 'STK-' + String(stockData.rows.length + 1).padStart(3, '0');
      if (hasSktCols) {
        stockData.sheet.appendRow([newStockId, productId, hedefDepoId, yeniStok, "'" + nowStr, "'" + todayStr, "'" + hesaplananSkt]);
      } else {
        stockData.sheet.appendRow([newStockId, productId, hedefDepoId, yeniStok, "'" + nowStr]);
      }
    }
    kontrolDepoId = hedefDepoId;
  }
  else if (islemTuru === 'CIKIS') {
    const sourceRow = findStockRow(productId, kaynakDepoId);
    oncekiStok = sourceRow ? Number(sourceRow.MevcutMiktar) : 0;
    if (oncekiStok < qty) {
      return { success: false, message: `Yetersiz stok! Mevcut miktar: ${oncekiStok}` };
    }
    yeniStok = oncekiStok - qty;
    stockData.sheet.getRange(sourceRow._rowIndex, 4).setValue(yeniStok);
    stockData.sheet.getRange(sourceRow._rowIndex, 5).setValue("'" + nowStr);
    kontrolDepoId = kaynakDepoId;
  }
  else if (islemTuru === 'TRANSFER') {
    const sourceRow = findStockRow(productId, kaynakDepoId);
    oncekiStok = sourceRow ? Number(sourceRow.MevcutMiktar) : 0;
    if (oncekiStok < qty) {
      return { success: false, message: `Transfer için kaynak depoda yetersiz stok! Mevcut: ${oncekiStok}` };
    }
    yeniStok = oncekiStok - qty;
    stockData.sheet.getRange(sourceRow._rowIndex, 4).setValue(yeniStok);
    stockData.sheet.getRange(sourceRow._rowIndex, 5).setValue("'" + nowStr);

    const targetRow = findStockRow(productId, hedefDepoId);
    if (targetRow) {
      const targetNew = Number(targetRow.MevcutMiktar) + qty;
      stockData.sheet.getRange(targetRow._rowIndex, 4).setValue(targetNew);
      stockData.sheet.getRange(targetRow._rowIndex, 5).setValue("'" + nowStr);
    } else {
      const newStockId = 'STK-' + String(stockData.rows.length + 1).padStart(3, '0');
      const inheritedSkt = (sourceRow && sourceRow.SonKullanmaTarihi) ? sourceRow.SonKullanmaTarihi : hesaplananSkt;
      if (hasSktCols) {
        stockData.sheet.appendRow([newStockId, productId, hedefDepoId, qty, "'" + nowStr, "'" + todayStr, "'" + inheritedSkt]);
      } else {
        stockData.sheet.appendRow([newStockId, productId, hedefDepoId, qty, "'" + nowStr]);
      }
    }
    kontrolDepoId = kaynakDepoId;
  }
  else if (islemTuru === 'SAYIM_DUZELTME') {
    const targetRow = findStockRow(productId, hedefDepoId);
    if (targetRow) {
      oncekiStok = Number(targetRow.MevcutMiktar);
      yeniStok = qty;
      stockData.sheet.getRange(targetRow._rowIndex, 4).setValue(yeniStok);
      stockData.sheet.getRange(targetRow._rowIndex, 5).setValue("'" + nowStr);
      if (hasSktCols && ozelSkt) {
        stockData.sheet.getRange(targetRow._rowIndex, 7).setValue("'" + ozelSkt);
      }
    } else {
      oncekiStok = 0;
      yeniStok = qty;
      const newStockId = 'STK-' + String(stockData.rows.length + 1).padStart(3, '0');
      if (hasSktCols) {
        stockData.sheet.appendRow([newStockId, productId, hedefDepoId, yeniStok, "'" + nowStr, "'" + todayStr, "'" + hesaplananSkt]);
      } else {
        stockData.sheet.appendRow([newStockId, productId, hedefDepoId, yeniStok, "'" + nowStr]);
      }
    }
    kontrolDepoId = hedefDepoId;
  }

  const kritikEsik = Number(targetProd.KritikStokEsigi) || 0;
  if (yeniStok < kritikEsik) {
    createNotification(
      notifSheet,
      'KRITIK_STOK',
      `Kritik Stok Uyarısı: ${urunEtiket}`,
      `${kontrolDepoId} deposunda ${urunEtiket} ürünü kritik eşiğin (${kritikEsik} ${targetProd.OlcuBirimi}) altına düştü! Güncel stok: ${yeniStok} ${targetProd.OlcuBirimi}.`,
      productId,
      kontrolDepoId,
      `${userId} (${userAdSoyad || ''})`
    );
  }

  txData.sheet.appendRow([
    newTxId, "'" + nowStr, islemTuru, productId,
    kaynakDepoId || '', hedefDepoId || '',
    qty, oncekiStok, yeniStok, aciklama || '-', userId, islemToken
  ]);

  checkAndNotifyExpiringStocks();

  return { success: true, message: `İşlem kaydedildi (${newTxId}). Güncel stok: ${yeniStok} ${targetProd.OlcuBirimi}` };
}

// 3B. SORUMLU ONAYI VERME
function approveOrRejectTransaction(payload) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
  } catch (e) {
    return { success: false, message: 'Sistem yoğun, lütfen tekrar deneyin.' };
  }

  try {
    const { approvalId, karar, userId, userAdSoyad, userRol } = payload;
    if (userRol !== 'Sorumlu') {
      return { success: false, message: 'Yetkisiz işlem! Yalnızca Sorumlular onay verebilir.' };
    }

    const appData = getSheetData('PendingApprovals');
    const targetApp = appData.rows.find(a => a.ApprovalID === approvalId);
    if (!targetApp) {
      return { success: false, message: 'Onay kaydı bulunamadı!' };
    }
    if (targetApp.Durum !== 'BEKLIYOR') {
      return { success: false, message: `Bu talep zaten sonuçlandırılmış (${targetApp.Durum}).` };
    }

    const sId = String(userId).trim();
    if (String(targetApp.Onay1UserID).trim() === sId || String(targetApp.Onay2UserID).trim() === sId) {
      return { success: false, message: 'Bu talebe daha önce onay verdiniz! İkinci onay başka bir sorumludan gelmelidir.' };
    }

    const { notifSheet } = ensureSystemSheets();
    const prodData = getSheetData('Products');
    const targetProd = prodData.rows.find(p => p.ProductID === targetApp.ProductID);
    const urunEtiket = formatProductLabelWithCode(targetProd, targetApp.ProductID);

    if (karar === 'REDDET') {
      appData.sheet.getRange(targetApp._rowIndex, 11).setValue('REDDEDILDI');
      createNotification(
        notifSheet,
        'ONAY_REDDEDILDI',
        `Talep Reddedildi (${approvalId}): ${urunEtiket}`,
        `${userAdSoyad} (ID: ${sId}), ${targetApp.TalepEdenAdSoyad} tarafından ${urunEtiket} ürünü için oluşturulan ${approvalId} kodlu yüksek miktarlı işlemi reddetti.`,
        targetApp.ProductID,
        targetApp.HedefDepoID || targetApp.KaynakDepoID,
        `${sId} (${userAdSoyad})`
      );
      return { success: true, message: `${approvalId} numaralı talep reddedildi.` };
    }

    if (!targetApp.Onay1UserID) {
      appData.sheet.getRange(targetApp._rowIndex, 12).setValue(sId);
      appData.sheet.getRange(targetApp._rowIndex, 13).setValue(userAdSoyad);
      return {
        success: true,
        message: `1. Sorumlu onayı (${userAdSoyad}) kaydedildi. İşlemin tamamlanması için 1 sorumlu onayı daha bekleniyor.`
      };
    } else {
      if (!targetProd) {
        return { success: false, message: 'İlgili ürün sistemde bulunamadı!' };
      }

      const execRes = executeStockUpdate({
        islemTuru: targetApp.IslemTuru,
        productId: targetApp.ProductID,
        targetProd: targetProd,
        kaynakDepoId: targetApp.KaynakDepoID,
        hedefDepoId: targetApp.HedefDepoID,
        qty: Number(targetApp.Miktar),
        aciklama: `${targetApp.Aciklama} [2 Sorumlu Onaylı: ${targetApp.Onay1AdSoyad} & ${userAdSoyad}]`,
        userId: targetApp.TalepEdenUserID,
        userAdSoyad: targetApp.TalepEdenAdSoyad,
        islemToken: targetApp.IslemToken
      });

      if (!execRes.success) {
        return execRes;
      }

      appData.sheet.getRange(targetApp._rowIndex, 11).setValue('ONAYLANDI');
      appData.sheet.getRange(targetApp._rowIndex, 14).setValue(sId);
      appData.sheet.getRange(targetApp._rowIndex, 15).setValue(userAdSoyad);

      createNotification(
        notifSheet,
        'ONAY_TAMAMLANDI',
        `2 Sorumlu Onayı Tamamlandı (${approvalId}): ${urunEtiket}`,
        `${targetApp.Onay1AdSoyad} ve ${userAdSoyad} onayı ile ${urunEtiket} (${targetApp.Miktar} ${targetProd.OlcuBirimi}) işlemi stoklara işlendi.`,
        targetApp.ProductID,
        targetApp.HedefDepoID || targetApp.KaynakDepoID,
        `${sId} (${userAdSoyad})`
      );

      return {
        success: true,
        message: `2. Sorumlu onayı tamamlandı! ${execRes.message}`
      };
    }
  } finally {
    lock.releaseLock();
  }
}

// 4. YENİ ÜRÜN EKLEME
function addNewProduct(payload) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
  } catch (e) {
    return { success: false, message: 'Sistem yoğun, lütfen tekrar deneyin.' };
  }

  try {
    const { urunKodu, urunAdi, urunGrubu, olcuBirimi, kritikEsik, stokSuresiGun, baslangicDepoId, baslangicMiktar, userId, userAdSoyad, userRol } = payload;

    if (userRol !== 'Sorumlu') {
      return { success: false, message: 'Yetkisiz işlem! Yeni ürün kartını yalnızca Depo Sorumlusu ekleyebilir.' };
    }

    const kod = String(urunKodu || '').trim().toUpperCase();
    const ad = String(urunAdi || '').trim();
    const grup = String(urunGrubu || 'Temel Gıda & Bakliyat').trim();
    const birim = String(olcuBirimi || 'Adet').trim();
    const esik = Number(kritikEsik);
    const rafOmru = Number(stokSuresiGun) || GROUP_DEFAULT_DAYS[grup] || 30;
    const ilkMiktar = Number(baslangicMiktar) || 0;

    if (!kod || !ad) {
      return { success: false, message: 'Ürün kodu ve ürün adı boş bırakılamaz!' };
    }
    if (isNaN(esik) || esik < 0 || ilkMiktar < 0 || rafOmru <= 0) {
      return { success: false, message: 'Kritik eşik, stok süresi ve miktar değerlerini kontrol edin!' };
    }

    const prodData = getSheetData('Products');
    if (prodData.rows.some(p => String(p.UrunKodu).trim().toUpperCase() === kod)) {
      return { success: false, message: `Bu ürün kodu (${kod}) sistemde zaten kayıtlı!` };
    }

    let maxNum = 0;
    prodData.rows.forEach(p => {
      const m = String(p.ProductID).match(/PRD-(\d+)/);
      if (m && Number(m[1]) > maxNum) maxNum = Number(m[1]);
    });
    const newProdId = 'PRD-' + String(maxNum + 1).padStart(3, '0');

    const hasGroupCol = prodData.headers.indexOf('UrunGrubu') !== -1;
    if (hasGroupCol) {
      prodData.sheet.appendRow([newProdId, kod, ad, birim, esik, '', grup, rafOmru]);
    } else {
      prodData.sheet.appendRow([newProdId, kod, ad, birim, esik, '', rafOmru]);
    }

    if (ilkMiktar > 0 && baslangicDepoId) {
      const stockData = getSheetData('Stock');
      const txData = getSheetData('StockTransactions');
      const { notifSheet } = ensureSystemSheets();
      const nowStr = getNowTR();
      const todayStr = getTodayDateStrTR();
      const sktStr = addDaysToTodayStr(rafOmru);
      const newStockId = 'STK-' + String(stockData.rows.length + 1).padStart(3, '0');
      const newTxId = 'TRX-' + String(txData.rows.length + 1).padStart(3, '0');
      const islemYapanLabel = `${userId} (${userAdSoyad || ''})`;
      const urunEtiket = `[${kod}] ${ad}`;

      stockData.sheet.appendRow([newStockId, newProdId, baslangicDepoId, ilkMiktar, "'" + nowStr, "'" + todayStr, "'" + sktStr]);
      txData.sheet.appendRow([
        newTxId, "'" + nowStr, 'GIRIS', newProdId, '', baslangicDepoId,
        ilkMiktar, 0, ilkMiktar, 'Yeni ürün kartı açılış stoğu', userId, 'NEW-PROD-' + Date.now()
      ]);

      if (ilkMiktar < esik) {
        createNotification(
          notifSheet, 'KRITIK_STOK',
          `Kritik Stok Uyarısı: ${urunEtiket}`,
          `${baslangicDepoId} deposunda ${urunEtiket} açılış stoğu (${ilkMiktar} ${birim}) kritik eşiğin (${esik} ${birim}) altında!`,
          newProdId, baslangicDepoId, islemYapanLabel
        );
      }

      checkAndNotifyExpiringStocks();
    }

    return { success: true, message: `Yeni ürün eklendi: [${kod}] ${ad} [${grup} • Stok Süresi: ${rafOmru} Gün]` };
  } finally {
    lock.releaseLock();
  }
}

// 5. ÜRÜNÜ TAMAMEN SİLME
function deleteProduct(payload) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
  } catch (e) {
    return { success: false, message: 'Sistem yoğun, lütfen tekrar deneyin.' };
  }

  try {
    const { productId, userId, userRol } = payload;

    if (userRol !== 'Sorumlu') {
      return { success: false, message: 'Yetkisiz işlem! Ürün silme yetkisi yalnızca Depo Sorumlusuna aittir.' };
    }

    const prodData = getSheetData('Products');
    const targetProd = prodData.rows.find(p => p.ProductID === productId);
    if (!targetProd) {
      return { success: false, message: 'Silinmek istenen ürün bulunamadı!' };
    }

    const stockData = getSheetData('Stock');
    const relatedStocks = stockData.rows.filter(s => s.ProductID === productId);
    const totalStock = relatedStocks.reduce((acc, s) => acc + (Number(s.MevcutMiktar) || 0), 0);

    const todayDate = parseDateOnlyTR(getTodayDateStrTR());
    const hasExpiredStock = relatedStocks.some(s => {
      const qty = Number(s.MevcutMiktar) || 0;
      if (qty <= 0 || !s.SonKullanmaTarihi) return false;
      const sktDate = parseDateOnlyTR(s.SonKullanmaTarihi);
      if (!sktDate || !todayDate) return false;
      const kalanGun = Math.round((sktDate.getTime() - todayDate.getTime()) / (1000 * 60 * 60 * 24));
      return kalanGun < 0;
    });

    if (totalStock > 0 && !hasExpiredStock) {
      return {
        success: false,
        message: `⚠️ UYARI: "${targetProd.UrunKodu} - ${targetProd.UrunAdi}" ürününün depolarda hâlâ ${totalStock} ${targetProd.OlcuBirimi} stoğu var ve son kullanma tarihi geçmemiş! Yalnızca stoğu 0 olan veya son kullanma tarihi geçmiş ürünler silinebilir.`
      };
    }

    relatedStocks.sort((a, b) => b._rowIndex - a._rowIndex).forEach(s => {
      stockData.sheet.deleteRow(s._rowIndex);
    });

    prodData.sheet.deleteRow(targetProd._rowIndex);

    const txData = getSheetData('StockTransactions');
    const nowStr = getNowTR();
    const newTxId = 'TRX-' + String(txData.rows.length + 1).padStart(3, '0');
    const silmeNedeni = hasExpiredStock
      ? `SKT geçmiş ürün imha/silme (${totalStock} ${targetProd.OlcuBirimi} stokla birlikte)`
      : `Stoksuz ürün kartı silme`;

    txData.sheet.appendRow([
      newTxId, "'" + nowStr, 'URUN_SILME', productId, '', '', totalStock, totalStock, 0,
      `${silmeNedeni}: ${targetProd.UrunKodu} - ${targetProd.UrunAdi}`,
      userId, 'DEL-PROD-' + Date.now()
    ]);

    return {
      success: true,
      message: hasExpiredStock
        ? `"${targetProd.UrunKodu} - ${targetProd.UrunAdi}" (SKT geçmiş, ${totalStock} ${targetProd.OlcuBirimi} stokla birlikte) sistemden silindi.`
        : `"${targetProd.UrunKodu} - ${targetProd.UrunAdi}" sistemden tamamen silindi.`
    };
  } finally {
    lock.releaseLock();
  }
}

// 5B. SADECE SKT'Sİ GEÇMİŞ STOK SATIRLARINI SİLME (SKT'Sİ GEÇMEYENLER STOKTA KALIR)
function deleteExpiredProductStocksOnly(payload) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
  } catch (e) {
    return { success: false, message: 'Sistem yoğun, lütfen tekrar deneyin.' };
  }

  try {
    const { productId, userId, userRol } = payload;

    if (userRol !== 'Sorumlu') {
      return { success: false, message: 'Yetkisiz işlem! Bu yetki yalnızca Depo Sorumlusuna aittir.' };
    }

    const prodData = getSheetData('Products');
    const targetProd = prodData.rows.find(p => p.ProductID === productId);
    if (!targetProd) {
      return { success: false, message: 'Ürün bulunamadı!' };
    }

    const stockData = getSheetData('Stock');
    const txData = getSheetData('StockTransactions');
    const todayDate = parseDateOnlyTR(getTodayDateStrTR());
    const nowStr = getNowTR();

    const expiredRows = [];
    stockData.rows.forEach(s => {
      if (s.ProductID !== productId) return;
      const qty = Number(s.MevcutMiktar) || 0;
      if (qty <= 0 || !s.SonKullanmaTarihi) return;
      const sktDate = parseDateOnlyTR(s.SonKullanmaTarihi);
      if (!sktDate || !todayDate) return;
      const kalanGun = Math.round((sktDate.getTime() - todayDate.getTime()) / (1000 * 60 * 60 * 24));

      if (kalanGun < 0) {
        expiredRows.push({ row: s, qty: qty });
      }
    });

    if (expiredRows.length === 0) {
      return {
        success: false,
        message: 'Bu ürünün son kullanma tarihi geçmiş herhangi bir stok kaydı bulunmuyor.'
      };
    }

    let totalDeletedQty = 0;
    expiredRows.forEach((item, idx) => {
      totalDeletedQty += item.qty;
      const newTxId = 'TRX-' + String(txData.rows.length + 1 + idx).padStart(3, '0');
      txData.sheet.appendRow([
        newTxId, "'" + nowStr, 'SKT_GECEN_SILME', productId,
        item.row.WarehouseID || '', '', item.qty, item.qty, 0,
        `SKT'si geçen stok kaydı silindi (geçmeyenler korundu): ${targetProd.UrunKodu} - ${targetProd.UrunAdi}`,
        userId, 'SKT-DEL-' + Date.now() + '-' + idx
      ]);
    });

    expiredRows.sort((a, b) => b.row._rowIndex - a.row._rowIndex).forEach(item => {
      stockData.sheet.deleteRow(item.row._rowIndex);
    });

    return {
      success: true,
      message: `"${targetProd.UrunKodu} - ${targetProd.UrunAdi}" ürününün SKT'si geçen ${totalDeletedQty} ${targetProd.OlcuBirimi} stoğu silindi. SKT'si geçmeyen stoklar korundu.`
    };
  } finally {
    lock.releaseLock();
  }
}

// 6. ÇEVRİMDIŞI KUYRUK EŞİTLEME
function syncOfflineTransactions(queue) {
  if (!queue || !Array.isArray(queue) || queue.length === 0) {
    return { success: true, syncedCount: 0, results: [] };
  }

  const results = [];
  let syncedCount = 0;

  queue.forEach(item => {
    const offlineTime = item.offlineTimestamp || getNowTR();
    item.aciklama = `${item.aciklama || '-'} [Çevrimdışı Kayıt: ${offlineTime}]`;
    const res = processStockTransaction(item);
    results.push(res);
    if (res && res.success) {
      syncedCount++;
    }
  });

  return {
    success: true,
    syncedCount: syncedCount,
    results: results
  };
}

// 7. SUNUM GÜNÜ DEMO VERİSİ (SADECE MANUEL ÇALIŞTIRILIR)
function seedPresentationDemoData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const prodSheet = ss.getSheetByName('Products');
  const stockSheet = ss.getSheetByName('Stock');
  const whSheet = ss.getSheetByName('Warehouses');
  if (!prodSheet || !stockSheet) {
    throw new Error('Products veya Stock sayfası bulunamadı.');
  }

  const fmtDate = (offsetDays) => {
    const d = new Date();
    d.setDate(d.getDate() + offsetDays);
    return "'" + Utilities.formatDate(d, TIMEZONE, 'yyyy-MM-dd');
  };
  const nowStr = "'" + getNowTR();
  const todayStr = fmtDate(0);

  let whIds = ['DEP-MERKEZ', 'DEP-SOGUK', 'DEP-REYON'];
  if (whSheet && whSheet.getLastRow() > 1) {
    const rows = whSheet.getRange(2, 1, whSheet.getLastRow() - 1, 1).getValues().flat();
    const filtered = rows
      .map(x => String(x || '').trim())
      .filter(x => x && x.toUpperCase() !== 'DEP-YARDIM');
    if (filtered.length > 0) whIds = filtered;
  }

  const groups = [
    { name: 'Taze Et & Tavuk', unit: 'kg', shelf: 4, minCrit: 10, maxCrit: 20, minQty: 25, maxQty: 60 },
    { name: 'Hamur İşleri & Ekmek', unit: 'Adet', shelf: 5, minCrit: 20, maxCrit: 40, minQty: 50, maxQty: 120 },
    { name: 'Sebze', unit: 'kg', shelf: 6, minCrit: 15, maxCrit: 30, minQty: 40, maxQty: 90 },
    { name: 'Meyve', unit: 'kg', shelf: 8, minCrit: 15, maxCrit: 30, minQty: 40, maxQty: 90 },
    { name: 'Süt & Süt Ürünleri', unit: 'Adet', shelf: 14, minCrit: 20, maxCrit: 40, minQty: 50, maxQty: 110 },
    { name: 'Şarküteri & İşlenmiş Et', unit: 'Paket', shelf: 25, minCrit: 15, maxCrit: 30, minQty: 40, maxQty: 95 },
    { name: 'Yumurta & Kahvaltılık', unit: 'Koli', shelf: 30, minCrit: 8, maxCrit: 15, minQty: 20, maxQty: 45 },
    { name: 'Atıştırmalık & Kuruyemiş', unit: 'Paket', shelf: 150, minCrit: 25, maxCrit: 50, minQty: 60, maxQty: 150 },
    { name: 'İçecekler, Çay & Kahve', unit: 'Adet', shelf: 270, minCrit: 30, maxCrit: 60, minQty: 75, maxQty: 180 },
    { name: 'Temel Gıda & Bakliyat', unit: 'kg', shelf: 365, minCrit: 25, maxCrit: 50, minQty: 65, maxQty: 160 },
    { name: 'Temizlik & Kağıt Ürünleri', unit: 'Rulo', shelf: 730, minCrit: 15, maxCrit: 30, minQty: 40, maxQty: 95 }
  ];

  const totalProducts = 200;
  const buckets = [];
  for (let i = 0; i < 2; i++) buckets.push('EXPIRED');
  for (let i = 0; i < 7; i++) buckets.push('EXP_1D');
  for (let i = 0; i < 7; i++) buckets.push('EXP_2_3D');
  for (let i = 0; i < 3; i++) buckets.push('LOW_STOCK');
  while (buckets.length < totalProducts) buckets.push('NORMAL');

  for (let i = buckets.length - 1; i > 0; i--) {
    const j = Math.floor(Math.random() * (i + 1));
    const tmp = buckets[i];
    buckets[i] = buckets[j];
    buckets[j] = tmp;
  }

  const prodHeaders = prodSheet.getRange(1, 1, 1, prodSheet.getLastColumn()).getValues()[0];
  const hasGroupCol = prodHeaders.indexOf('UrunGrubu') !== -1;

  const prodRows = [];
  const stockRows = [];

  for (let i = 1; i <= totalProducts; i++) {
    const prodId = 'PRD-' + String(i).padStart(3, '0');
    const kod = 'MKT-' + String(i).padStart(3, '0');
    const grp = groups[i % groups.length];
    const ad = `${grp.name.split(' ')[0]} Ürünü ${i}`;
    const esik = grp.minCrit + Math.floor(Math.random() * (grp.maxCrit - grp.minCrit + 1));
    const whId = whIds[i % whIds.length];

    const mode = buckets[i - 1];
    let qty = grp.minQty + Math.floor(Math.random() * (grp.maxQty - grp.minQty + 1));
    let sktOffset = 15 + Math.floor(Math.random() * 120);

    if (mode === 'EXPIRED') {
      sktOffset = -(1 + (i % 2));
    } else if (mode === 'EXP_1D') {
      sktOffset = 1;
    } else if (mode === 'EXP_2_3D') {
      sktOffset = 2 + (i % 2);
    } else if (mode === 'LOW_STOCK') {
      qty = Math.max(1, Math.floor(esik * 0.4));
      sktOffset = 20 + Math.floor(Math.random() * 90);
    } else {
      sktOffset = 10 + Math.floor(Math.random() * 180);
    }

    if (hasGroupCol) {
      prodRows.push([prodId, kod, ad, grp.unit, esik, '', grp.name, grp.shelf]);
    } else {
      prodRows.push([prodId, kod, ad, grp.unit, esik, '', grp.shelf]);
    }

    stockRows.push([
      'STK-' + String(i).padStart(3, '0'),
      prodId,
      whId,
      qty,
      nowStr,
      todayStr,
      fmtDate(sktOffset)
    ]);
  }

  if (prodSheet.getLastRow() > 1) {
    prodSheet.getRange(2, 1, prodSheet.getLastRow() - 1, prodSheet.getLastColumn()).clearContent();
  }
  if (stockSheet.getLastRow() > 1) {
    stockSheet.getRange(2, 1, stockSheet.getLastRow() - 1, stockSheet.getLastColumn()).clearContent();
  }

  prodSheet.getRange(2, 1, prodRows.length, prodRows[0].length).setValues(prodRows);
  stockSheet.getRange(2, 1, stockRows.length, stockRows[0].length).setValues(stockRows);
}

// 8. MEVCUT ÜRÜNLERİ BOZMADAN SADECE 3 KRİTİK STOK BIRAK (MANUEL ÇALIŞTIRILIR)
function setOnlyThreeCriticalStocks() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const prodSheet = ss.getSheetByName('Products');
  const stockSheet = ss.getSheetByName('Stock');

  if (!prodSheet || !stockSheet) {
    throw new Error('Products veya Stock sayfası bulunamadı.');
  }

  const prodData = prodSheet.getDataRange().getValues();
  const prodHeaders = prodData[0];
  const prodIdIdx = prodHeaders.indexOf('ProductID');
  const critIdx = prodHeaders.indexOf('KritikStokEsigi');

  if (prodIdIdx === -1 || critIdx === -1) {
    throw new Error('Products sayfasında ProductID veya KritikStokEsigi sütunu bulunamadı.');
  }

  const critMap = {};
  for (let i = 1; i < prodData.length; i++) {
    const pId = String(prodData[i][prodIdIdx] || '').trim();
    if (pId) critMap[pId] = Number(prodData[i][critIdx]) || 0;
  }

  const stockData = stockSheet.getDataRange().getValues();
  const stockHeaders = stockData[0];
  const sProdIdx = stockHeaders.indexOf('ProductID');
  const sQtyIdx = stockHeaders.indexOf('MevcutMiktar');

  if (sProdIdx === -1 || sQtyIdx === -1) {
    throw new Error('Stock sayfasında ProductID veya MevcutMiktar sütunu bulunamadı.');
  }

  const criticalProductIds = [];
  for (let i = 1; i < stockData.length; i++) {
    const pId = String(stockData[i][sProdIdx] || '').trim();
    if (pId && !criticalProductIds.includes(pId)) {
      criticalProductIds.push(pId);
      if (criticalProductIds.length === 3) break;
    }
  }

  for (let i = 1; i < stockData.length; i++) {
    const pId = String(stockData[i][sProdIdx] || '').trim();
    const esik = critMap[pId] || 10;
    const isCritical = criticalProductIds.includes(pId);

    const yeniMiktar = isCritical
      ? Math.max(1, Math.floor(esik * 0.4))
      : Math.max(esik + 25, Math.ceil(esik * 1.5));

    stockSheet.getRange(i + 1, sQtyIdx + 1).setValue(yeniMiktar);
  }
}

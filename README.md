# Depo<sup>WMS</sup> — Akıllı Market & Depo Yönetim Sistemi

**DepoWMS**, Google Sheets ve Google Apps Script altyapısı üzerinde çalışan; merkez depo, soğuk hava deposu, yardım deposu ve market reyonlarını tek merkezden yönetmek için geliştirilmiş web tabanlı bir **Depo Yönetim Sistemi (WMS)** uygulamasıdır.

> Hızlı, güvenli, barkodlu ve son kullanma tarihi (SKT) takipli stok yönetimi.

---

## Uygulamaya Giriş (Canlı Demo)

Sistemi doğrudan tarayıcı üzerinden görüntülemek ve test etmek için aşağıdaki bağlantıyı kullanabilirsiniz:

* **Web Uygulaması Linki:** [DepoWMS Uygulamasını Aç](https://script.google.com/macros/s/AKfycbyOvSKL4vfTO8NeZmgBCQ3FnWNuDot0InLn1yaavQ0MjFJnz7fWcGCvq4Yob7WyNkPKzQ/exec)
* **Google Sheets Veritabanı :** [Tablo Bağlantısı](https://docs.google.com/spreadsheets/d/1G6OshwLfONO4L__hahfJIlZK8c6Eu98OthTz15W7jGA/edit?usp=sharing)

*(Not: Test etmek için giriş ekranında tanımlı `User ID` ve şifre bilgilerinizi kullanabilirsiniz.)*

---

## Proje Ekibi (Geliştiriciler)

Bu proje aşağıdaki ekip tarafından geliştirilmiştir:

| Ad Soyad | Rol / Sorumluluk | İletişim / GitHub |
| :--- | :--- | :--- |
| **Talha Yıldız** | Endüstri Mühendisliği Öğrencisi • Proje Geliştirici | [GitHub Profili](https://github.com/Talha4207) |
| **Melahat Azime Nur Demirel** | Endüstri Mühendisliği Öğrencisi • Proje Geliştirici  |
| **Hasan Burak Köse** | Endüstri Mühendisliği Öğrencisi • Proje Geliştirici | 
| **Ege İsmail Çokakar** | Endüstri Mühendisliği Öğrencisi • Proje Geliştirici | 

---

## Öne Çıkan Özellikler

* **Depo & Raf Bazlı Stok Takibi:** Tüm depoları ayrı ayrı veya birleşik olarak görüntüleme; ürün grubu, kritik stok ve SKT filtresiyle anlık arama.
* **Konum Barkodu Üretimi (Code128):** Her ürün için `Ürün Kodu - Depo Kodu - Raf Kodu` yapısında otomatik barkod oluşturma ve büyütülmüş etiket görünümü.
* **Son Kullanma Tarihi (SKT) & Yardım Deposu Uyarıları:** Ürün grubuna göre otomatik raf ömrü hesaplama, süresi ≤3 gün kalanları öne çıkarma ve SKT'si geçen stokları ürün kartını bozmadan ayrı olarak temizleme.
* **Çift Sorumlu Onay Mekanizması:** Belirli miktar sınırları üzerindeki (100 Adet, 100 Paket, 20 Kg, 50 Litre, 10 Koli, 20 Kutu, 20 Rulo ve üzeri) giriş/çıkış işlemlerinde **2 farklı sorumlunun onayı** olmadan stok güncellenmez.
* **Çevrimdışı (Offline) Kuyruk Desteği:** İnternet kesintisi durumunda yapılan işlemler cihaz hafızasında (`localStorage`) saklanır ve bağlantı geri geldiğinde otomatik olarak sisteme aktarılır.
* **Yetkilendirme & Güvenlik:** Tekil oturum kontrolü, rol bazlı arayüz (Sorumlu / Çalışan), işlem onay pencereleri ve TC Kimlik doğrulamalı şifre sıfırlama.
* **İşlem Geçmişi & Bildirim Kutusu:** GMT+3 (İstanbul) zaman damgalı hareket kayıtları ve okunabilirlik takibi olan bildirim merkezi.

---

## Kullanılan Teknolojiler

* **Backend & Veritabanı:** Google Apps Script (`Code.gs`), Google Sheets
* **Frontend:** HTML5, CSS3 (Canlı Lacivert & Saks Mavisi tema), Vanilla JavaScript
* **Kütüphaneler:** Bootstrap 5.3, Bootstrap Icons, JsBarcode 3.11, Google Fonts (*Plus Jakarta Sans*)

---

## Dosya Yapısı

* `Code.gs` — Sunucu tarafı iş mantığı, Google Sheets bağlantısı, onay ve oturum yönetimi
* `Index.html` — Kullanıcı arayüzü, barkod render, offline kuyruk ve istemci tarafı kontrolleri
* `README.md` — Proje tanıtımı ve kurulum dokümantasyonu

---

## Kurulum (Google Apps Script)

1. Bir Google Sheets dosyası oluşturun ve **Uzantılar > Apps Script** menüsünü açın.
2. Proje içinde `Code.gs` ve `Index.html` dosyalarını oluşturup bu depodaki kodları yapıştırın.
3. Sağ üstten **Dağıt > Yeni dağıtım** seçeneğine tıklayın.
4. Tür olarak **Web uygulaması** seçin, erişim ayarını ihtiyacınıza göre belirleyip **Dağıt** butonuna basın.
5. Oluşturulan Web App URL'si üzerinden uygulamaya erişebilirsiniz.

---

## Lisans

Bu proje eğitim ve kişisel geliştirme amaçlı olarak hazırlanmıştır.

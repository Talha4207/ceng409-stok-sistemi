# Anadolu WMS – Mobil Depo ve Stok Takip Sistemi
**Pamukkale Üniversitesi Endüstri Mühendisliği Bölümü**  
**CENG 409 – Sistem Analizi ve Tasarımı Dönem Projesi (2026–2027)**

## Proje Hakkında
Bu proje; 5 farklı depo (Ana Arka Depo, Soğuk Hava Deposu, Market Satış Reyonları, Temizlik & Kozmetik Deposu, Meyve & Sebze Soğuk Odası) ve 200+ ürünlük market kataloğu üzerinde anlık stok girişi, çıkışı, depolar arası transfer ve fiziksel sayım işlemlerini yönetmek için geliştirilmiş mobil uyumlu bir web uygulamasıdır.

## Kullanılan Teknolojiler
* **Ön Yüz (Frontend):** HTML5, CSS3, Bootstrap 5 (Mobil ve Masaüstü Uyumlu)
* **Arka Plan İş Mantığı (Backend):** Google Apps Script (`Code.gs`)
* **Veritabanı:** Google Sheets (7 ilişkisel tablo: `Users`, `Warehouses`, `Products`, `Stock`, `StockTransactions`, `PendingApprovals`, `Notifications`)

## Temel Özellikler
* **Rol Bazlı Yetkilendirme:** Depo Personeli ve Depo Sorumlusu için ayrıştırılmış ekran ve işlem yetkileri.
* **Çift Sorumlu Onay Mekanizması:** 100 Adet veya 20 Kg üzerindeki yüksek miktarlı işlemlerde 2 farklı sorumlu onayı.
* **Otomatik SKT Takibi:** 11 farklı ürün grubuna göre raf ömrü (4–730 gün) hesaplama ve süresi ≤3 gün kalan ürünler için otomatik bildirim.
* **Eşzamanlılık ve Hata Koruması:** `LockService` kilidi, mükerrer işlem token'ı ve işlem öncesi özet onay penceresi.

## Canlı Uygulama ve Test Hesapları
* **Canlı Web App Bağlantısı:** `https://script.google.com/macros/s/AKfycbzYu-X5l5e2tWmEiB9BppZ513RJObinHI666Zg72VCfJA3DAt9Ii6Kiw5udWhrq2u0trw/exec`
* **Depo Sorumlusu Test Hesabı:** User ID: `101` | Şifre: `1234`
* **Depo Personeli Test Hesabı:** User ID: `201` | Şifre: `1234`

## Proje Ekibi
* Talha Yıldız
* Melahat Azime Nur Demirel
* Ege İsmail Çokakar
* Hasan Burak Köse

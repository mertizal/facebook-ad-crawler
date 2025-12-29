# 🕵️ Facebook Ad Library Crawler & Analyzer

Bu proje, Facebook Reklam Kütüphanesi (Ad Library) üzerindeki reklam verilerini otomatik olarak tarayan, analiz eden ve yapılandırılmış bir Excel raporuna dönüştüren uçtan uca bir web crawler sistemidir.

## 🚀 Öne Çıkan Özellikler
- **Dinamik Veri Çekme:** Selenium kullanarak Facebook'un dinamik yüklenen (lazy load) reklam kartlarını tarar.
- **Akıllı Veri Ayrıştırma:** Reklam detaylarındaki erişim sayılarını, yaş, cinsiyet ve konum gibi hedefleme bilgilerini parse eder.
- **Web Arayüzü:** Kullanıcı dostu bir HTML arayüzü ile URL girişi ve süreç takibi sağlar.
- **Konteyner Yapısı:** Docker ortamında hem `headless` (arka planda) hem de normal tarayıcı modunda çalışabilir.
- **Nginx Entegrasyonu:** Web arayüzü Nginx üzerinden bir şirket subdomaini altında servis edilecek şekilde yapılandırılmıştır.
- **Güvenli API:** İşlemler Flask API üzerinden yürütülür ve Token tabanlı bir güvenlik mekanizması içerir.

## 🛠️ Teknolojiler
- **Backend:** Python, Flask
- **Otomasyon:** Selenium WebDriver (Chrome)
- **Veri İşleme:** Openpyxl (Excel Export), JSON Parsing
- **Frontend:** HTML5, CSS3, JavaScript (Fetch API)
- **DevOps:** Docker, Nginx, Environment Variables (.env)


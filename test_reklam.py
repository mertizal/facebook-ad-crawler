# app.py  (Flask sürümü)
import time
import json
import os
from typing import Optional
from urllib.parse import urlparse
from dotenv import load_dotenv
import logging

load_dotenv()

from flask import Flask, request, jsonify, send_from_directory, abort
from flask_cors import CORS

from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill
# import chromedriver_autoinstaller
# chromedriver_autoinstaller.install()


# Selenium imports
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException
from selenium.webdriver.chrome.service import Service

app = Flask(__name__)
CORS(app, resources={r"*": {"origins": "*"}})
app.logger.setLevel(logging.INFO)

def _is_valid_url(url: str) -> bool:
    try:
        parsed = urlparse(url)
        return parsed.scheme in ("http", "https") and parsed.netloc != ""
    except Exception:
        return False

def _build_driver(headless: bool = True):
    """
    Chromedriver'ı ya PATH içinden alır (varsayılan) ya da CHROMEDRIVER_PATH ortam değişkeninden.
    Sistemde yüklü bir Chrome/Chromium bulunmalı.
    """
    
    options = webdriver.ChromeOptions()
    if headless:
        try:
            options.add_argument("--headless=new")
        except Exception:
            options.add_argument("--headless")
        options.add_argument("--no-sandbox")
        options.add_argument("--disable-dev-shm-usage")
        options.add_argument("--disable-gpu")
    options.add_argument("--window-size=1920,1055")
    options.add_argument("--disable-notifications")
    options.add_argument("--disable-popup-blocking")
    # Tarayıcı Dili
    options.add_argument("--lang=tr")
    options.add_experimental_option('prefs', {'intl.accept_languages': 'tr,tr_TR'}) 

    chromedriver_path = os.environ.get("CHROMEDRIVER_PATH")
    if chromedriver_path:
        service = Service(executable_path=chromedriver_path)
        driver = webdriver.Chrome(service=service, options=options)
    else:
        driver = webdriver.Chrome(options=options)

    return driver

def parse_dropdown_content(content):
    """
    Dropdown içeriğini parse eder ve başlıklara göre ayırır.
    """
    sections = {}
    current_section = None
    current_content = []
    
    lines = content.split('\n')
    
    # Ana başlıkları belirle
    main_headers = ['Avrupa Birliği', 'AB reklam hedef kitlesi', 'AB reklam yayını']
    
    for line in lines:
        line = line.strip()
        if not line:
            continue
            
        # Ana başlık mı kontrol et
        if line in main_headers or line.endswith('Konum') or line == 'Yaş' or line == 'Cinsiyet' or line == 'Erişim':
            if current_section and current_content:
                sections[current_section] = '\n'.join(current_content)
            current_section = line
            current_content = []
        else:
            if current_section:
                current_content.append(line)
    
    # Son bölümü ekle
    if current_section and current_content:
        sections[current_section] = '\n'.join(current_content)
    
    # Erişim sayısını ayrı olarak çıkar
    if 'Erişim' in sections:
        erisim_content = sections['Erişim']
        lines = erisim_content.split('\n')
        if lines:
            # İlk satır genelde sadece sayıdır
            first_line = lines[0].strip()
            if first_line.isdigit():
                sections['Erişim Sayısı'] = first_line
                # Geriye kalan açıklamayı Erişim'de tut
                sections['Erişim'] = '\n'.join(lines[1:])
    
    return sections


def save_to_excel(results, filename):
    """
    Sonuçları Excel dosyasına yazar.
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "Reklam Verileri"
    
    # Başlık satırı - dropdown içeriklerini ayrıştırarak dinamik başlıklar oluştur
    base_headers = ["Kart No", "Kart Metni", "Zaman"]
    
    # Tüm benzersiz dropdown başlıklarını topla
    all_dropdown_headers = set()
    for result in results:
        dropdown_content = result.get("dropdown_icerik", "")
        if dropdown_content and not dropdown_content.startswith("ERROR:"):
            sections = parse_dropdown_content(dropdown_content)
            all_dropdown_headers.update(sections.keys())
    
    # Başlıkları sabit bir sırada tutmak için
    dropdown_headers_ordered = [
        'Erişim Sayısı',
        'Avrupa Birliği',
        'Konum',
        'Yaş',
        'Cinsiyet',
        'Erişim',
        'AB reklam hedef kitlesi',
        'AB reklam yayını'
    ]
    
    # Sadece mevcut olan başlıkları kullan
    dropdown_headers = [h for h in dropdown_headers_ordered if h in all_dropdown_headers]
    
    # Diğer başlıkları ekle (sırada olmayanlar)
    for header in sorted(all_dropdown_headers):
        if header not in dropdown_headers:
            dropdown_headers.append(header)
    
    headers = base_headers + dropdown_headers
    ws.append(headers)
    
    # Başlık stilini ayarla
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF", size=12)
    
    for col_num in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_num)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
    
    # Veri satırları
    for result in results:
        row_data = [
            result.get("kart_index"),
            result.get("kart_metni"),
            result.get("zaman")
        ]
        
        # Dropdown içeriğini parse et
        dropdown_content = result.get("dropdown_icerik", "")
        if dropdown_content and not dropdown_content.startswith("ERROR:"):
            sections = parse_dropdown_content(dropdown_content)
            for header in dropdown_headers:
                row_data.append(sections.get(header, ""))
        else:
            # Hata varsa veya içerik yoksa boş bırak
            for _ in dropdown_headers:
                row_data.append(dropdown_content if dropdown_content.startswith("ERROR:") else "")
        
        ws.append(row_data)
    
    # Sütun genişliklerini ayarla
    ws.column_dimensions['A'].width = 10  # Kart No
    ws.column_dimensions['B'].width = 60  # Kart Metni
    ws.column_dimensions['C'].width = 20  # Zaman
    ws.column_dimensions['D'].width = 15  # Erişim Sayısı (sayı olduğu için dar)
    
    # Dropdown sütunları için genişlik
    for col_idx in range(5, len(headers) + 1):
        ws.column_dimensions[chr(64 + col_idx)].width = 50
    
    # Tüm hücrelere text wrap uygula
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")
    
    wb.save(filename)

def run_selenium_job(url: str, headless: bool = True):
    """
    Blocking fonksiyon — Selenium ile sayfayı dolaşır, sonuçları excel'e yazar ve dict döner.
    """
    driver = _build_driver(headless=headless)
    try:
        driver.get(url)
        driver.execute_script("window.scrollTo(0,1)")
        wait = WebDriverWait(driver, 15)

        # POP-UP KAPATMA (orijinal XPATH korundu)
        
        try:
            pop_up_button = WebDriverWait(driver, 7).until(
                EC.element_to_be_clickable((By.XPATH, os.getenv('POPUP_KAPATMA_XPATH')))
            )
            pop_up_button.click()
            time.sleep(1)
        except TimeoutException:
            pass

        # KARTLAR VE BUTON XPATH'leri (orijinal)
        

        wait.until(EC.presence_of_all_elements_located((By.XPATH, os.getenv('KARTLAR_XPATH'))))

        islenmi_indexler = set()
        results = []

        while True:
            kartlar = driver.find_elements(By.XPATH, os.getenv('KARTLAR_XPATH'))
            mevcut_kart_sayisi = len(kartlar)
            
            app.logger.info(f"Kart durumu: Şu anda {mevcut_kart_sayisi} kart var, {len(islenmi_indexler)} tanesi işlendi.")
            
            islenecek_kart = None
            for index, kart in enumerate(kartlar):
                if index not in islenmi_indexler:
                    islenecek_kart = (index, kart)
                    break
            
            if not islenecek_kart:
                app.logger.info("İşlenecek kart kalmadı, yeni kart yüklenecek")
                driver.execute_script("window.scrollTo(0, document.body.scrollHeight);")
                time.sleep(2)
                yeni_kartlar = driver.find_elements(By.XPATH, os.getenv('KARTLAR_XPATH'))
                if len(yeni_kartlar) > mevcut_kart_sayisi:
                    app.logger.info(f"Yeni kartlar yüklendi: {mevcut_kart_sayisi} -> {len(yeni_kartlar)}")
                    continue
                else:
                    app.logger.info(f"Tüm {mevcut_kart_sayisi} kart işlendi, yeni kart yok. Döngü sonlandırılıyor.")
                    break
            
            kart_index_real, kart = islenecek_kart
            kart_index = kart_index_real + 1
            
            try:
                app.logger.info(f">>> KART {kart_index} İŞLENMEYE BAŞLANDI")
                driver.execute_script("arguments[0].scrollIntoView(true);", kart)
                time.sleep(1)
                
                if len(islenmi_indexler) % 10 == 0 and len(islenmi_indexler) > 0:
                    driver.execute_script("window.scrollBy(0, 500);")
                    time.sleep(1.5)
                
                kart_metni = kart.text
                app.logger.info(f"Kart {kart_index} metni alındı: {kart_metni[:50]}...")

                try:
                    buton = kart.find_element(By.XPATH, os.getenv('BUTON_XPATH'))
                    app.logger.info(f"Kart {kart_index} - Buton bulundu, buton metni: '{buton.text}'")
                except Exception as e:
                    app.logger.warning(f"Kart {kart_index} - Buton bulunamadı: {type(e).__name__}")
                    islenmi_indexler.add(kart_index_real)
                    continue
                    
                if buton.text != 'Reklam Detaylarını Gör':
                    app.logger.warning(f"Kart {kart_index} - Buton metni eşleşmedi. Beklenen: 'Reklam Detaylarını Gör', Bulunan: '{buton.text}'")
                    islenmi_indexler.add(kart_index_real)
                    continue

                app.logger.info(f"Kart {kart_index} - Butona tıklanıyor...")
                driver.execute_script("arguments[0].click();", buton)
                time.sleep(1.5)

                try:
                    app.logger.info(f"Kart {kart_index} - Dropdown butonu aranıyor...")
                    dropdown_buton = driver.find_element(By.XPATH, os.getenv('DROPDOWN_BUTON_XPATH'))
                    app.logger.info(f"Kart {kart_index} - Dropdown butonu bulundu, tıklanıyor...")
                    driver.execute_script("arguments[0].scrollIntoView(true);", dropdown_buton)
                    time.sleep(0.5)
                    driver.execute_script("arguments[0].click();", dropdown_buton)
                    time.sleep(1.0)
                    
                    app.logger.info(f"Kart {kart_index} - İçerik elementi aranıyor...")
                    icerik_element = driver.find_element(By.XPATH, os.getenv('ICERIK_XPATH'))
                    icerik_metni = icerik_element.text
                    app.logger.info(f"Kart {kart_index} - İçerik metni alındı: {icerik_metni[:50]}...")
                except Exception as e:
                    icerik_metni = f"ERROR: {type(e).__name__} - {str(e)}"
                    app.logger.error(f"Kart {kart_index} - Dropdown/İçerik hatası: {icerik_metni}")

                try:
                    app.logger.info(f"Kart {kart_index} - Kapatma butonu aranıyor...")
                    kapatma_butonu = driver.find_element(By.XPATH, os.getenv('KAPATMA_BUTONU_XPATH'))
                    driver.execute_script("arguments[0].click();", kapatma_butonu)
                    app.logger.info(f"Kart {kart_index} - Modal kapatıldı")
                except Exception as e:
                    app.logger.warning(f"Kart {kart_index} - Kapatma butonu bulunamadı, ESC deneniyor: {type(e).__name__}")
                    try:
                        driver.find_element(By.TAG_NAME, "body").send_keys(Keys.ESCAPE)
                    except Exception:
                        pass

                veri = {
                    "kart_index": kart_index,
                    "kart_metni": kart_metni,
                    "dropdown_icerik": icerik_metni,
                    "zaman": time.strftime("%Y-%m-%d %H:%M:%S")
                }
                app.logger.info(f"✓ KART {kart_index} BAŞARIYLA İŞLENDİ VE KAYDEDİLDİ")
                results.append(veri)
                islenmi_indexler.add(kart_index_real)

            except Exception as e:
                islenmi_indexler.add(kart_index_real)
                app.logger.error(f"!!! Kart {kart_index} işlenirken beklenmedik hata: {type(e).__name__} - {str(e)}")
                try:
                    driver.find_element(By.TAG_NAME, "body").send_keys(Keys.ESCAPE)
                    time.sleep(0.2)
                except Exception:
                    pass
                continue

        ts = int(time.time())
        excel_folder = os.path.join(os.getcwd(), "excel")
        os.makedirs(excel_folder, exist_ok=True)
        excel_filename = f"erisim_karti_{ts}.xlsx"
        excel_path = os.path.join(excel_folder, excel_filename)

        save_to_excel(results, excel_path)
        app.logger.info(f"İşlem tamamlandı. {len(results)} kart bulundu. Dosya: {excel_filename}")

        return {"status": "ok", "saved_file": excel_filename, "found_cards": len(results)}
    
    finally:
        try:
            driver.quit()
        except Exception:
            pass


@app.route("/download/<path:filename>", methods=["GET"])
def download_file(filename):
    # excel klasöründen güvenli şekilde dosya döndür
    excel_dir = os.path.join(os.getcwd(), "excel")
    file_path = os.path.join(excel_dir, filename)
    if os.path.exists(file_path) and os.path.isfile(file_path):
        app.logger.info(f"Dosya indirme isteği: {filename}")
        return send_from_directory(directory=excel_dir, path=filename, as_attachment=True)
    else:
        app.logger.warning(f"İndirilmek istenen dosya bulunamadı: {filename}")
        return abort(404, description="Dosya bulunamadı")


@app.route("/run", methods=["POST"])
def run_endpoint():
    data = request.get_json(silent=True)
    if not data:
        return jsonify({"error": "JSON body gerekli"}), 400
    
    token = data.get("token")
    EXPECTED_TOKEN = os.getenv('API_TOKEN')

    if EXPECTED_TOKEN:
        if not token or token != EXPECTED_TOKEN:
            app.logger.error("API isteği: Geçersiz veya eksik API Erişim Token'ı.")
            return jsonify({"error": "Geçersiz veya eksik API Erişim Token'ı"}), 401
        app.logger.info("API Token doğrulandı.")

    url = data.get("url") or data.get("Url") or data.get("URL")
    headless = data.get("headless", True)

    if not url or not isinstance(url, str) or not _is_valid_url(url):
        return jsonify({"error": "Geçerli bir 'url' alanı gönderin (http/https)"}), 400

    try:
        # Blocking call — isteği yapan client job tamamlanana kadar bekler
        result = run_selenium_job(url, bool(headless))
        return jsonify(result)
    except Exception as e:
        # Hata detayını döndür (geliştirme aşamasında faydalı)
        
        return jsonify({"error": f"Selenium hata: {type(e).__name__} - {str(e)}"}), 500


if __name__ == "__main__":
    # Flask built-in server (geliştirme için). Docker içinde python3 app.py ile çalıştır.
    app.run(host=os.getenv('HOST'), port=os.getenv('PORT'), debug=False)

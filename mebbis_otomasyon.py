# =============================================
# MEBBİS Otomasyon - Hasandede İlkokulu - Orhan ALKAN
# Versiyon: 1.3 (09.04.2026)
# Çalışıyor: Evet
# Son test: 09.04.2026
# Değişiklik yapma: Sadece acil durumda
# =============================================

import os
import sys
import time
import pandas as pd
from tkinter import Tk
from tkinter.filedialog import askopenfilename, askdirectory, askopenfilename as askfile
import tkinter.messagebox as msgbox

# === SELENIUM İÇİN GEREKLİ HIDDEN IMPORT (PyInstaller için kritik) ===
import selenium
import selenium.webdriver
import selenium.webdriver.chrome.webdriver
import selenium.webdriver.chrome.service
import selenium.webdriver.chrome.options

from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC

# ====================== SÜTUN İNDEKSLERİ ======================
COL_TC           = 0
COL_ADI          = 1
COL_IL           = 2
COL_ILCE         = 3
COL_BUCAK        = 4
COL_KOY          = 5
COL_MAHALLE      = 6
COL_MEZRA        = 7
COL_FARKLI_IL    = 8
COL_FARKLI_ILCE  = 9
COL_FARKLI_OKUL  = 10

# ====================== CHROMEDRIVER YOLU ======================
def get_chromedriver_path():
    """Chromedriver yolunu bulur. Tek exe modunda da doğru çalışır."""
    
    if getattr(sys, 'frozen', False):
        base_path = sys._MEIPASS
    else:
        base_path = os.path.dirname(os.path.abspath(__file__))
    
    driver_path = os.path.join(base_path, "drivers", "chromedriver.exe")
    
    if os.path.exists(driver_path):
        print(f"✅ Chromedriver varsayılan yolda bulundu: {driver_path}")
        return driver_path

    print("⚠️ Varsayılan chromedriver bulunamadı. Kullanıcıdan yol isteniyor...")
    
    root = Tk()
    root.withdraw()
    
    # Önce klasör seçtir
    secilen_klasor = askdirectory(
        title="Chromedriver klasörünü seçin (içinde chromedriver.exe olmalı)",
        initialdir=os.path.expanduser("~")
    )
    
    if secilen_klasor:
        yeni_yol = os.path.join(secilen_klasor, "chromedriver.exe")
        if os.path.exists(yeni_yol):
            print(f"✅ Kullanıcı klasör seçti: {yeni_yol}")
            return yeni_yol
        else:
            msgbox.showwarning("Uyarı", 
                "Seçtiğiniz klasörde 'chromedriver.exe' bulunamadı.\nŞimdi dosyayı direkt seçin.")
    
    # Direkt dosya seçtir
    driver_dosyasi = askfile(
        title="chromedriver.exe dosyasını seçin",
        filetypes=[("ChromeDriver", "chromedriver.exe"), ("Tüm dosyalar", "*.*")]
    )
    
    if driver_dosyasi and os.path.exists(driver_dosyasi):
        print(f"✅ Kullanıcı chromedriver.exe seçti: {driver_dosyasi}")
        return driver_dosyasi
    
    msgbox.showerror("Hata", "Chromedriver seçilmedi veya bulunamadı.\nProgram kapatılıyor.")
    raise SystemExit("❌ Chromedriver olmadan devam edilemez.")


def excel_dosyasi_sec():
    Tk().withdraw()
    dosya_yolu = askopenfilename(filetypes=[("Excel files", "*.xls *.xlsx")])
    if not dosya_yolu:
        raise SystemExit("❌ Dosya seçilmedi.")
    engine = "xlrd" if dosya_yolu.endswith(".xls") else "openpyxl"
    df = pd.read_excel(dosya_yolu, engine=engine, header=0)
    print(f"✅ Excel yüklendi: {len(df)} satır")
    return df


def chrome_ac():
    os.system('start chrome --remote-debugging-port=9222 --user-data-dir="C:\\chrome_debug_mebbis" "https://mebbis.meb.gov.tr"')
    print("✅ Chrome açıldı.")


def baglan():
    options = Options()
    options.debugger_address = "127.0.0.1:9222"

    driver = webdriver.Chrome(
        service=Service(get_chromedriver_path()),
        options=options
    )
    print("✅ Chrome'a bağlanıldı.")
    return driver


# ====================== GERİ KALAN KOD (DEĞİŞMEDİ) ======================

def icerik_frame_gec(driver):
    driver.switch_to.default_content()
    if driver.find_elements(By.ID, "rgYaklasikMaliyetler_ctl00"):
        print("   ✅ Tablo ana frame'de bulundu.")
        return
    def tara(derinlik=0):
        if derinlik > 3: return False
        for iframe in driver.find_elements(By.TAG_NAME, "iframe"):
            try:
                driver.switch_to.frame(iframe)
                if driver.find_elements(By.ID, "rgYaklasikMaliyetler_ctl00"):
                    print("   ✅ Tablo iframe içinde bulundu.")
                    return True
                if tara(derinlik + 1): return True
                driver.switch_to.parent_frame()
            except:
                driver.switch_to.default_content()
        return False
    tara()


def grid_yuklenene_kadar_bekle(driver):
    icerik_frame_gec(driver)
    wait = WebDriverWait(driver, 35)
    try:
        wait.until(EC.presence_of_element_located((By.XPATH, "//table[@id='rgYaklasikMaliyetler_ctl00']")))
        print("   ✅ Tablo bulundu ve yüklendi.")
    except:
        print("   ⚠️ Grid bekleme timeout.")


def combobox_sec(driver, wait, input_id, dropdown_id, value):
    if bos_mu(value): return
    val = str(value).strip()
    print(f"   → Combobox: {input_id.split('_')[-2]} → '{val}'")

    input_el = wait.until(EC.element_to_be_clickable((By.ID, input_id)))
    input_el.clear()
    input_el.send_keys(val)
    time.sleep(1.0)

    try:
        arrow = driver.find_element(By.ID, input_id.replace("_Input", "_Arrow"))
        arrow.click()
    except:
        input_el.click()

    time.sleep(1.0)

    items = driver.find_elements(By.XPATH, f"//div[@id='{dropdown_id}']//li[contains(@class,'rcbItem')]")
    for item in items:
        if item.text.strip().upper() == val.upper():
            try:
                item.click()
                print(f"   ✅ Tam eşleşme seçildi: {item.text.strip()}")
                break
            except:
                try:
                    driver.execute_script("arguments[0].click();", item)
                    print(f"   ✅ JS ile seçildi: {item.text.strip()}")
                    break
                except:
                    pass
    else:
        if items:
            try:
                items[0].click()
                print(f"   ⚠️ Tam eşleşme yok → İlk öğe seçildi")
            except:
                pass

    time.sleep(0.6)
    try:
        input_el.send_keys(Keys.TAB)
        print("   → TAB ile sonraki alana geçildi")
    except:
        pass


def bos_mu(value):
    return pd.isna(value) or str(value).strip() == ""


def popup_frame_gec(driver):
    driver.switch_to.default_content()
    for iframe in driver.find_elements(By.TAG_NAME, "iframe"):
        try:
            driver.switch_to.frame(iframe)
            if driver.find_elements(By.ID, "wndOgrenci_C_txtOgrenciAdSoyad"):
                return
            driver.switch_to.parent_frame()
        except:
            driver.switch_to.default_content()


def popup_veri_gir(driver, df):
    popup_frame_gec(driver)
    wait = WebDriverWait(driver, 20)

    ogrenci_adi = wait.until(EC.presence_of_element_located((By.ID, "wndOgrenci_C_txtOgrenciAdSoyad"))).get_attribute("value").strip()
    print(f"\n   📌 Popup → {ogrenci_adi}")

    eslesme = df[df.iloc[:, COL_ADI].astype(str).str.strip().str.upper() == ogrenci_adi.upper()]
    if eslesme.empty:
        print("   ❌ Excel'de bulunamadı")
        return False

    satir = eslesme.iloc[0]

    combobox_sec(driver, wait, "wndOgrenci_C_cmbOgrenciIl_Input", "wndOgrenci_C_cmbOgrenciIl_DropDown", satir.iloc[COL_IL])
    time.sleep(2.2)

    combobox_sec(driver, wait, "wndOgrenci_C_cmbOgrenciIlce_Input", "wndOgrenci_C_cmbOgrenciIlce_DropDown", satir.iloc[COL_ILCE])
    time.sleep(0.9)

    combobox_sec(driver, wait, "wndOgrenci_C_cmbOgrenciBucak_Input", "wndOgrenci_C_cmbOgrenciBucak_DropDown", satir.iloc[COL_BUCAK])
    time.sleep(0.8)

    combobox_sec(driver, wait, "wndOgrenci_C_cmbOgrenciKoy_Input", "wndOgrenci_C_cmbOgrenciKoy_DropDown", satir.iloc[COL_KOY])
    time.sleep(0.8)

    combobox_sec(driver, wait, "wndOgrenci_C_cmbOgrenciMahalle_Input", "wndOgrenci_C_cmbOgrenciMahalle_DropDown", satir.iloc[COL_MAHALLE])

    if not bos_mu(satir.iloc[COL_MEZRA]):
        try:
            driver.find_element(By.ID, "wndOgrenci_C_txtOgrenciMezra").send_keys(str(satir.iloc[COL_MEZRA]).strip())
        except:
            pass

    try:
        cb = driver.find_element(By.ID, "wndOgrenci_C_checkFarkliOkul")
        if not bos_mu(satir.iloc[COL_FARKLI_IL]):
            if "rbChecked" not in cb.get_attribute("class"):
                cb.click()
                time.sleep(1.5)
            combobox_sec(driver, wait, "wndOgrenci_C_cmbFarkliIl_Input", "wndOgrenci_C_cmbFarkliIl_DropDown", satir.iloc[COL_FARKLI_IL])
            time.sleep(1.0)
            combobox_sec(driver, wait, "wndOgrenci_C_cmbFarkliIlce_Input", "wndOgrenci_C_cmbFarkliIlce_DropDown", satir.iloc[COL_FARKLI_ILCE])
            time.sleep(0.8)
            combobox_sec(driver, wait, "wndOgrenci_C_cmbFarkliOkul_Input", "wndOgrenci_C_cmbFarkliOkul_DropDown", satir.iloc[COL_FARKLI_OKUL])
    except:
        pass

    try:
        kaydet_btn = wait.until(EC.element_to_be_clickable((By.ID, "wndOgrenci_C_btnOgrenciAdd_input")))
        driver.execute_script("arguments[0].click();", kaydet_btn)
        print(f"   💾 KAYDEDİLDİ → {ogrenci_adi}")
    except Exception as e:
        print(f"   ❌ Kaydet hatası: {e}")

    driver.switch_to.default_content()
    try:
        WebDriverWait(driver, 20).until_not(EC.presence_of_element_located((By.ID, "RadWindowWrapper_wndOgrenci")))
    except:
        pass
    return True


def isle_tablo(driver, df):
    SATIR_XPATH = "//table[@id='rgYaklasikMaliyetler_ctl00']//tr[contains(@id,'rgYaklasikMaliyetler_ctl00__')]"

    islenen = atlanan = hatali = tarama = 0

    while True:
        tarama += 1
        grid_yuklenene_kadar_bekle(driver)
        satirlar = driver.find_elements(By.XPATH, SATIR_XPATH)
        print(f"\n🔄 [Tarama #{tarama}] {len(satirlar)} satır okundu...")

        hedef_satir = None
        adres_eksik_var = False

        for satir in satirlar:
            try:
                adres_src = satir.find_element(By.XPATH, "./td[5]//img").get_attribute("src") or ""
                if "rejecticon" not in adres_src: continue
                adres_eksik_var = True

                ilce_src = satir.find_element(By.XPATH, ".//img[contains(@id,'imgcolILCE_ONAY')]").get_attribute("src") or ""
                if "tickicon" in ilce_src:
                    atlanan += 1
                    continue

                hedef_satir = satir
                break
            except:
                continue

        if not adres_eksik_var:
            print("\n🎉 TÜM ADRESLER GİRİLDİ!")
            break
        if hedef_satir is None:
            print("\n⚠️ İşlenecek satır kalmadı.")
            break

        try:
            edit_btn = hedef_satir.find_element(By.XPATH, ".//input[contains(@src,'editicon.png')]")
            driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", edit_btn)
            edit_btn.click()
            print("   ✏️ Edit butonuna tıklandı.")
        except:
            hatali += 1
            continue

        driver.switch_to.default_content()
        WebDriverWait(driver, 15).until(EC.presence_of_element_located((By.ID, "RadWindowWrapper_wndOgrenci")))
        time.sleep(1.0)

        if popup_veri_gir(driver, df):
            islenen += 1
        else:
            hatali += 1

        time.sleep(1.2)

    print(f"\n🏁 SONUÇ → İşlenen: {islenen} | Atlanan: {atlanan} | Hatalı: {hatali}")


# ====================== MAIN ======================
if __name__ == "__main__":
    df = excel_dosyasi_sec()
    print("Bu program Bartın Ulus Hasandede İlkokulu müdürü Orhan ALKAN tarafından yapılmıştır.")
    print("Görüş ve önerileriniz için kurufasulye02@gmail.com, @kurufasulye02 Telegram")
    input("\nEnter → Chrome açılsın...")
    chrome_ac()
    
    input("\nTablo sayfasına geldikten sonra Enter'a basın...")
    
    driver = baglan()
    
    print("\n" + "="*65)
    print("          TABLO SAYFASINA GELDİNİZ")
    print("="*65)
    
    print("\n⏳ Tablonun tam yüklenmesi için geri sayım başlıyor...")
    
    for i in range(10, 0, -1):
        print(f"   🚀 İşlem {i} saniye sonra başlayacak...     ", end="\r")
        
        try:
            table = driver.find_element(By.XPATH, "//table[@id='rgYaklasikMaliyetler_ctl00']")
            driver.execute_script("arguments[0].scrollIntoView({block: 'end'});", table)
            time.sleep(0.35)
            driver.execute_script("window.scrollTo(0, 0);")
        except:
            pass
        
        time.sleep(1)
    
    print("\n" + " "*60)
    print("✅ Geri sayım tamamlandı. Otomasyon başlıyor...\n")
    
    isle_tablo(driver, df)
    
    input("\nİşlem bitti. Enter ile çık...")
    try:
        driver.quit()
    except:
        pass
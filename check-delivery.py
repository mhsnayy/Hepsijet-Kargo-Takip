import pandas as pd
import time
import random
from curl_cffi import requests
from typing import Dict, Any, Optional

class HepsijetTrackingService:
    BASE_URL = "https://website-backend.hepsijet.com/server/tms/webDeliveryTracking"

    def __init__(self):
        self.headers = {
            "Accept": "application/json, text/plain, */*",
            "Origin": "https://www.hepsijet.com",
            "Referer": "https://www.hepsijet.com/"
        }

    def fetch_tracking_data(self, tracking_no: str) -> Dict[str, Any]:
        params = {"customerDeliveryNo": tracking_no}
        try:
            response = requests.get(
                self.BASE_URL, 
                params=params, 
                headers=self.headers, 
                impersonate="chrome110", 
                timeout=15
            )
            response.raise_for_status() 
            return response.json()
        except Exception as e:
            return {"error": True, "message": "Bağlantı Hatası / Bloklandı"}

    def get_status_message(self, tracking_no: str) -> str:
        response_data = self.fetch_tracking_data(tracking_no)

        if response_data.get("error"):
            return response_data["message"]

        data = response_data.get("data")
        if not data or len(data) == 0:
            return "Kargoya verilmemiş"

        package_info = data[0]
        current_location = package_info.get("currentLocation", "Konum bilgisi yok")
        last_transaction = package_info.get("lastTransaction", "Son işlem bilgisi yok")
        
        return f"{current_location} ({last_transaction})"


def robust_read_file(file_path: str) -> Optional[pd.DataFrame]:
    """
    Farklı karakter kodlamaları ve ayırıcıları (separator) deneyerek
    dosyayı en güvenli şekilde okumaya çalışan Fallback mekanizması.
    """
    if file_path.endswith('.xlsx') or file_path.endswith('.xls'):
        try:
            return pd.read_excel(file_path)
        except Exception as e:
            print(f"[!] Excel okuma hatası: {e}")
            return None

    # CSV için olası Türkiye e-ticaret varyasyonları
    encodings = ['utf-8', 'utf-8-sig', 'utf-16', 'cp1254', 'iso-8859-9']
    separators = [',', ';', '\t']

    for enc in encodings:
        for sep in separators:
            try:
                # Düşük bellek kullanımı için chunk kullanmadan tümünü dener
                df = pd.read_csv(file_path, encoding=enc, sep=sep, engine='python')
                
                # Eğer doğru okuduysa, sütun sayısının 1'den büyük olmasını bekleriz 
                # (yanlış ayırıcıda her şeyi tek sütuna yığar)
                if len(df.columns) > 1 and 'Sipariş No' in df.columns:
                    print(f"[*] Dosya başarıyla çözümlendi (Format: {enc}, Ayırıcı: '{sep}')")
                    return df
            except Exception:
                continue
                
    return None

def process_orders(input_file: str, output_file: str):
    print(f"[*] Dosya okunuyor: {input_file}")
    
    df = robust_read_file(input_file)
    
    if df is None:
        print("[!] Kritik Hata: Dosya hiçbir formatta okunamadı veya 'Sipariş No' sütunu eksik.")
        return

    required_cols = ['Sipariş No', 'Kargo Takip Numarası']
    for col in required_cols:
        if col not in df.columns:
            print(f"[!] Hata: Dosyada '{col}' sütunu bulunamadı!")
            print(f"[*] Bulunan Sütunlar: {df.columns.tolist()}")
            return

    service = HepsijetTrackingService()
    results = []

    total_rows = len(df)
    print(f"[*] Toplam {total_rows} satır bulundu. İşlem başlıyor...\n")

    for index, row in df.iterrows():
        siparis_no = str(row['Sipariş No']).strip()
        takip_no = str(row['Kargo Takip Numarası']).strip()

        # Eksik, NaN, None veya boş string kontrolü
        if pd.isna(row['Kargo Takip Numarası']) or takip_no.lower() in ['nan', 'none', 'null', '']:
            durum = "Kargo numarası yok"
        else:
            durum = service.get_status_message(takip_no)
            time.sleep(random.uniform(0.5, 1.5))

        print(f"[{index + 1}/{total_rows}] Sipariş: {siparis_no} | Takip: {takip_no} | Durum: {durum}")
        
        results.append({
            "Sipariş No": siparis_no,
            "Kargo Takip Numarası": takip_no if durum != "Kargo numarası yok" else "-",
            "Durum": durum
        })

    result_df = pd.DataFrame(results)
    result_df.to_excel(output_file, index=False, engine='openpyxl')
    
    print(f"\n[+] İşlem tamamlandı! Sonuçlar '{output_file}' dosyasına kaydedildi.")

if __name__ == "__main__":
    GIRIS_DOSYASI = "Siparisler_20052026172207.csv" 
    CIKIS_DOSYASI = "Siparis_Durumlari_Sonuc.xlsx"
    
    process_orders(GIRIS_DOSYASI, CIKIS_DOSYASI)
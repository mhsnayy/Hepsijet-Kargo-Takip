import pandas as pd
import time
import random
import threading
import customtkinter as ctk
from tkinter import filedialog, messagebox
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
                self.BASE_URL, params=params, headers=self.headers, 
                impersonate="chrome110", timeout=15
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
    if file_path.endswith('.xlsx') or file_path.endswith('.xls'):
        try:
            return pd.read_excel(file_path)
        except Exception:
            return None
    encodings = ['utf-8', 'utf-8-sig', 'utf-16', 'cp1254', 'iso-8859-9']
    separators = [',', ';', '\t']
    for enc in encodings:
        for sep in separators:
            try:
                df = pd.read_csv(file_path, encoding=enc, sep=sep, engine='python')
                if len(df.columns) > 1 and 'Sipariş No' in df.columns:
                    return df
            except Exception:
                continue
    return None

class App(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("Hepsijet Kargo Takip Aracı")
        self.geometry("600x450")
        
        self.input_file = None
        
        # UI Elementleri
        self.btn_select = ctk.CTkButton(self, text="Dosya Seç (Excel/CSV)", command=self.select_file)
        self.btn_select.pack(pady=20)
        
        self.lbl_file = ctk.CTkLabel(self, text="Seçilen Dosya: Yok")
        self.lbl_file.pack(pady=5)
        
        self.progress_bar = ctk.CTkProgressBar(self, width=400)
        self.progress_bar.pack(pady=20)
        self.progress_bar.set(0)
        
        self.btn_start = ctk.CTkButton(self, text="İşlemi Başlat", command=self.start_processing, state="disabled")
        self.btn_start.pack(pady=10)
        
        self.textbox = ctk.CTkTextbox(self, width=500, height=200)
        self.textbox.pack(pady=10)

    def log(self, message):
        self.textbox.insert("end", message + "\n")
        self.textbox.see("end")

    def select_file(self):
        file_path = filedialog.askopenfilename(filetypes=[("Excel ve CSV Dosyaları", "*.xlsx *.xls *.csv")])
        if file_path:
            self.input_file = file_path
            self.lbl_file.configure(text=f"Seçilen Dosya: {file_path.split('/')[-1]}")
            self.btn_start.configure(state="normal")

    def start_processing(self):
        # İşlem başlamadan önce kullanıcıdan kayıt yerini seçmesini istiyoruz
        save_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel Dosyası", "*.xlsx")],
            title="Sonuçları Nereye Kaydedelim?",
            initialfile="Kargo_Sorgu_Sonucu.xlsx"
        )
        
        # Kullanıcı "İptal" e basarsa işlemi durdur
        if not save_path:
            return

        self.btn_start.configure(state="disabled")
        self.btn_select.configure(state="disabled")
        self.textbox.delete("0.0", "end")
        self.progress_bar.set(0)
        
        # Kayıt yolunu thread içindeki metoda gönderiyoruz
        threading.Thread(target=self.process_orders, args=(save_path,), daemon=True).start()

    def process_orders(self, output_file):
        self.log(f"[*] Dosya okunuyor: {self.input_file}")
        df = robust_read_file(self.input_file)
        
        if df is None:
            self.log("[!] Kritik Hata: Dosya okunamadı veya format hatalı.")
            self.reset_ui()
            return

        required_cols = ['Sipariş No', 'Kargo Takip Numarası']
        for col in required_cols:
            if col not in df.columns:
                self.log(f"[!] Hata: Dosyada '{col}' sütunu bulunamadı!")
                self.reset_ui()
                return

        # HAYALET SATIR ÇÖZÜMÜ (Data Cleansing)
        # Kargo Takip Numarası 'NaN' olan veya boş bırakılan satırları toptan sil.
        df['Kargo Takip Numarası'] = df['Kargo Takip Numarası'].astype(str).str.strip()
        df = df[~df['Kargo Takip Numarası'].str.lower().isin(['nan', 'none', 'null', ''])]
        
        total_rows = len(df)
        if total_rows == 0:
            self.log("[!] İşlenecek geçerli satır bulunamadı. Dosyayı kontrol et.")
            self.reset_ui()
            return

        service = HepsijetTrackingService()
        results = []
        self.log(f"[*] Toplam {total_rows} GERÇEK sipariş bulundu. Başlıyor...")

        for index, (df_index, row) in enumerate(df.iterrows()):
            siparis_no = str(row['Sipariş No']).strip()
            takip_no = str(row['Kargo Takip Numarası'])

            durum = service.get_status_message(takip_no)
            
            # WAF için Jitter (sapma) süresini biraz genişlettim
            time.sleep(random.uniform(1.0, 2.5))

            self.log(f"[{index + 1}/{total_rows}] {siparis_no} -> {durum}")
            self.progress_bar.set((index + 1) / total_rows)

            results.append({
                "Sipariş No": siparis_no,
                "Kargo Takip Numarası": takip_no,
                "Durum": durum
            })

        result_df = pd.DataFrame(results)
        result_df.to_excel(output_file, index=False, engine='openpyxl')
        
        self.log(f"\n[+] İşlem tamamlandı! Sonuçlar kaydedildi:\n{output_file}")
        messagebox.showinfo("Başarılı", f"İşlem tamamlandı!\nExcel dosyası başarıyla oluşturuldu:\n{output_file}")
        self.reset_ui()

    def reset_ui(self):
        self.btn_start.configure(state="normal")
        self.btn_select.configure(state="normal")

if __name__ == "__main__":
    app = App()
    app.mainloop()
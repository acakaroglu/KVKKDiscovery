import csv
import os
import re
import tkinter as tk
from tkinter import filedialog, messagebox, Label, Toplevel, Text
import pandas as pd
import pdfplumber
import docx2txt
import datetime

# T.C. kimlik numarası için regex
tc_regex = re.compile(r'\b\d{11}\b')


class PersonalDataScanner:
    def __init__(self, root):
        self.root = root
        self.root.title("KVKP by BT Solutions - Demo")

        # Kurum adı ve lisans bilgileri için dosya yolu
        self.data_file_path = "C:/Windows/Temp/KVKP/data.txt"
        os.makedirs(os.path.dirname(self.data_file_path), exist_ok=True)

        # Başlık ve versiyon metni
        title_label = Label(root, text="T.C. Kimlik Numarası Tarama Programı", font=("Helvetica", 14, "bold"))
        title_label.pack(pady=20)

        # Kurum adı etiketi
        self.company_label = Label(root, text="KURUM ADI:", font=("Helvetica", 10))
        self.company_label.pack(pady=5)

        # Klasör label'ı
        self.folder_label = Label(root, text="Taranan Klasör: ", font=("Helvetica", 10))
        self.folder_label.pack(pady=5)

        # Versiyon bilgisi ve "BeniOku" butonunu aynı satıra yerleştirmek için Frame oluştur
        version_frame = tk.Frame(self.root)
        version_frame.pack(side=tk.BOTTOM, anchor='e', pady=5)

        version_label = Label(version_frame, text="v2.8 Demo", font=("Helvetica", 10))  # Demo Versiyon
        version_label.pack(side=tk.LEFT)

        # Lisanslı sürüm veya lisanssız sürüm göstergesi
        self.license_status_label = Label(version_frame, text="Lisanssız Sürüm", font=("Helvetica", 10), fg="red")
        self.license_status_label.pack(side=tk.LEFT, padx=10)

        # Lisans butonu
        self.license_button = tk.Button(version_frame, text="Lisans", command=self.enter_license)
        self.license_button.pack(side=tk.LEFT, padx=10)

        # Klasör Seç ve Tarama Başlat butonlarını yan yana yerleştirmek için Frame oluştur
        button_frame = tk.Frame(self.root)
        button_frame.pack(pady=10)

        self.select_button = tk.Button(button_frame, text="Klasör Seç", command=self.select_folder)
        self.select_button.pack(side=tk.LEFT, padx=10)

        self.scan_button = tk.Button(button_frame, text="Tarama Başlat", command=self.start_scan)
        self.scan_button.pack(side=tk.LEFT, padx=10)

        self.selected_folder = ""
        self.scan_results = []  # Tarama sonuçlarını depolamak için liste
        self.is_licensed = False  # Başlangıçta lisanssız

        # 100 adet potansiyel lisans kodu oluşturma
        self.potential_licenses = self.generate_license_codes()

        # Program başlatıldığında kurum adı ve lisans bilgilerini dosyadan yükle
        self.load_data()

        self.create_widgets()

    def create_widgets(self):
        self.export_button = tk.Button(self.root, text="CSV Olarak Dışa Aktar", command=self.export_results,
                                       state=tk.DISABLED)
        self.export_button.pack(pady=5)

        self.result_text = tk.Text(self.root, height=15, width=50)
        self.result_text.pack(pady=10)

        # Özet bölümünü oluştur
        self.summary_label = Label(self.root, text="", font=("Helvetica", 10))
        self.summary_label.pack(pady=5)

    def generate_license_codes(self):
        # Lisans kodlarını BT-YYYY-001 formatında oluştur
        current_year = datetime.datetime.now().year
        return [f"BT-{current_year}-MK-{str(i).zfill(3)}" for i in range(1, 101)]

    def save_data(self):
        """Kurum adı ve lisans bilgilerini dosyaya kaydeder."""
        with open(self.data_file_path, "w") as file:
            file.write(f"{self.company_label.cget('text')}\n")
            file.write(f"Lisanslı:{self.is_licensed}\n")

    def load_data(self):
        """Program başlatıldığında dosyadan kurum adı ve lisans bilgilerini yükler."""
        if os.path.exists(self.data_file_path):
            with open(self.data_file_path, "r") as file:
                lines = file.readlines()
                if lines:
                    company_name = lines[0].strip()
                    license_status = lines[1].strip().split(":")[1] == 'True'
                    self.company_label.config(text=company_name)
                    if license_status:
                        self.is_licensed = True
                        self.license_status_label.config(text="Lisanslı Sürüm", fg="green")
                    else:
                        self.is_licensed = False
                        self.license_status_label.config(text="Lisanssız Sürüm", fg="red")

    def enter_license(self):
        license_window = Toplevel(self.root)
        license_window.title("Lisans ve Kurum Girişi")

        label1 = Label(license_window, text="Lisans Anahtarını Girin:")
        label1.pack(pady=10)

        license_entry = tk.Entry(license_window)
        license_entry.pack(pady=10)

        label2 = Label(license_window, text="Kurum Adını Girin:")
        label2.pack(pady=10)

        company_entry = tk.Entry(license_window)
        company_entry.pack(pady=10)

        submit_button = tk.Button(license_window, text="Gönder", command=lambda: self.submit_license_and_company(license_entry, company_entry))
        submit_button.pack(pady=10)

    def submit_license_and_company(self, license_entry, company_entry):
        entered_license = license_entry.get()
        entered_company = company_entry.get()

        if entered_license in self.potential_licenses:
            self.is_licensed = True
            self.license_status_label.config(text="Lisanslı Sürüm", fg="green")
            messagebox.showinfo("Başarılı", "Lisans doğrulandı. Program tam fonksiyonel hale getirildi.")
        else:
            self.is_licensed = False
            self.license_status_label.config(text="Lisanssız Sürüm", fg="red")
            messagebox.showwarning("Hata", "Geçersiz lisans anahtarı.")

        self.company_label.config(text=f"KURUM ADI: {entered_company}")
        self.save_data()

    def select_folder(self):
        self.selected_folder = filedialog.askdirectory()
        if self.selected_folder:
            self.folder_label.config(text=f"Taranan Klasör: {self.selected_folder}")
        else:
            messagebox.showwarning("Uyarı", "Lütfen bir klasör seçin!")

    def start_scan(self):
        if not self.selected_folder:  # Seçilen klasör yoksa
            messagebox.showwarning("Uyarı", "Lütfen bir klasör seçin!")
            return

        self.result_text.delete(1.0, tk.END)  # Önceki sonuçları temizle
        self.scan_results.clear()  # Önceki tarama sonuçlarını temizle
        self.tc_count = 0  # T.C. kimlik sayısı
        self.scan_folder(self.selected_folder)

        if not self.scan_results:  # Tarama sonuçları yoksa
            self.result_text.insert(tk.END, "Sonuç bulunamadı.\n")
        else:
            self.export_button.config(state=tk.NORMAL)

        self.summary_label.config(
            text=f"Bulunan T.C. Kimlik Numarası: {self.tc_count}"
        )

    def scan_folder(self, folder):
        for root, dirs, files in os.walk(folder):
            for file in files:
                file_path = os.path.join(root, file)
                self.scan_file(file_path)

    def scan_file(self, file_path):
        try:
            if file_path.endswith(('.txt', '.xls', '.xlsx', '.pdf', '.csv', '.doc', '.docx')):
                content = ""
                if file_path.endswith('.txt'):
                    with open(file_path, 'r', encoding='utf-8', errors='ignore') as f:
                        content = f.read()
                elif file_path.endswith(('.xls', '.xlsx')):
                    df = pd.read_excel(file_path)
                    content = df.to_string()
                elif file_path.endswith('.pdf'):
                    with pdfplumber.open(file_path) as pdf:
                        content = "\n".join([page.extract_text() for page in pdf.pages if page.extract_text()])
                elif file_path.endswith('.csv'):
                    df = pd.read_csv(file_path)
                    content = df.to_string()
                elif file_path.endswith('.docx'):
                    content = docx2txt.process(file_path)

                self.scan_content(content, file_path)

        except Exception as e:
            print(f"Hata: {e}")

    def scan_content(self, content, file_path):
        # T.C. kimlik numarası için algoritma
        tc_numbers = re.findall(r'\b\d{11}\b', content)
        for tc_number in tc_numbers:
            if self.tckimlikno_dogrulama(tc_number):
                self.tc_count += 1
                result_line = f"Dosya Yolu: {file_path}\nBulunan T.C. Kimlik Numarası: {tc_number}\n-------------------------------\n"
                self.result_text.insert(tk.END, result_line)
                self.scan_results.append((file_path, 'T.C. Kimlik Numarası', tc_number))

    def tckimlikno_dogrulama(self, tc_number):
        """T.C. Kimlik numarasını doğrulama algoritması"""
        if len(tc_number) != 11 or not tc_number.isdigit():
            return False
        digits = [int(d) for d in tc_number]
        if digits[0] == 0:
            return False
        odd_sum = sum(digits[0:9:2])
        even_sum = sum(digits[1:8:2])
        tenth_digit = (7 * odd_sum - even_sum) % 10
        eleventh_digit = (sum(digits[0:10]) % 10)
        return digits[9] == tenth_digit and digits[10] == eleventh_digit

    def export_results(self):
        if not self.is_licensed:
            messagebox.showwarning("Lisans Gerekli", "CSV'ye veri aktarmak için geçerli bir lisans girilmelidir.")
            return

        export_path = filedialog.asksaveasfilename(defaultextension=".csv", filetypes=[("CSV files", "*.csv")])
        if not export_path:
            return

        try:
            with open(export_path, mode='w', newline='', encoding='utf-8') as file:
                writer = csv.writer(file)
                writer.writerow(["Dosya Yolu", "Veri Türü", "Bulunan Veri"])
                for result in self.scan_results:
                    writer.writerow(result)

            messagebox.showinfo("Başarılı", "Sonuçlar başarıyla dışa aktarıldı.")
            self.clear_results()  # Sonuçları temizle
        except Exception as e:
            messagebox.showerror("Hata", f"Sonuçlar dışa aktarılırken bir hata oluştu: {e}")

    def clear_results(self):
        self.result_text.delete(1.0, tk.END)
        self.scan_results.clear()
        self.summary_label.config(text="")
        self.export_button.config(state=tk.DISABLED)  # Dışa aktar butonunu devre dışı bırak


if __name__ == "__main__":
    root = tk.Tk()
    app = PersonalDataScanner(root)
    root.mainloop()

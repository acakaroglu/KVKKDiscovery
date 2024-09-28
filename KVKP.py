import csv
import os
import re
import tkinter as tk
from tkinter import filedialog, messagebox, Label, Toplevel, Text
import docx2txt
import pandas as pd
import pdfplumber
import pythoncom
from win32com.client import Dispatch
from tkinter import ttk  # Progress bar için gerekli
import datetime

# Sabit ve cep telefon numarası için yeni regex'ler
fixed_phone_regex = re.compile(r'(?<!\d)(0?)([2348]{1})\s?(\d{2})\s?[-]?\s?(\d{3})\s?[-]?\s?(\d{2})\s?[-]?\s?(\d{2})(?!\d)')
mobile_phone_regex = re.compile(r'(?<!\d)(0?)(5)\s?(\d{2})\s?[-]?\s?(\d{3})\s?[-]?\s?(\d{2})\s?[-]?\s?(\d{2})(?!\d)')
email_regex = re.compile(r'[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}')

class PersonalDataScanner:
    def __init__(self, root):
        self.root = root
        self.root.title("KVKP by BT Solutions")

        # Kurum adı ve lisans bilgileri için dosya yolu
        self.data_file_path = "C:/Windows/Temp/KVKP/data.txt"
        os.makedirs(os.path.dirname(self.data_file_path), exist_ok=True)

        # Başlık ve versiyon metni
        title_label = Label(root, text="Kişisel Veri Keşif Programı", font=("Helvetica", 14, "bold"))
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

        version_label = Label(version_frame, text="v2.8", font=("Helvetica", 10))  # Versiyon 2.8
        version_label.pack(side=tk.LEFT)

        # Lisanslı sürüm veya lisanssız sürüm göstergesi
        self.license_status_label = Label(version_frame, text="Lisanssız Sürüm", font=("Helvetica", 10), fg="red")
        self.license_status_label.pack(side=tk.LEFT, padx=10)

        # "BeniOku" butonu
        self.readme_button = tk.Button(version_frame, text="BeniOku", command=self.show_readme)
        self.readme_button.pack(side=tk.LEFT, padx=10)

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

        # Tarama Süreci yazısı ve progress bar'ı aynı hizada göstermek için Frame oluştur
        progress_frame = tk.Frame(self.root)
        progress_frame.pack(pady=10)

        # "Tarama Süreci" metni
        progress_label = Label(progress_frame, text="Tarama Süreci", font=("Helvetica", 10))
        progress_label.pack(side=tk.LEFT, padx=10)

        # Progress bar ekle
        self.progress_bar = ttk.Progressbar(progress_frame, orient="horizontal", length=300, mode="determinate")
        self.progress_bar.pack(side=tk.LEFT)

        # Progress yüzdelik gösterim ekle
        self.progress_percentage_label = Label(progress_frame, text="0%", font=("Helvetica", 10))
        self.progress_percentage_label.pack(side=tk.LEFT, padx=10)

        # Kişisel veri tiplerini onay kutularını tek satıra yerleştirmek için Frame oluştur
        checkbox_frame = tk.Frame(self.root)
        checkbox_frame.pack(pady=5)

        # "Tümü" onay kutusu
        self.all_selected_var = tk.BooleanVar()
        self.all_checkbox = tk.Checkbutton(checkbox_frame, text="Tümü", variable=self.all_selected_var, command=self.toggle_all_checkboxes)
        self.all_checkbox.pack(side=tk.LEFT, padx=10)

        # T.C. kimlik numarası tarama onay kutusu
        self.tc_scan_var = tk.BooleanVar()
        self.tc_checkbox = tk.Checkbutton(checkbox_frame, text="TCKimlik", variable=self.tc_scan_var)
        self.tc_checkbox.pack(side=tk.LEFT, padx=10)

        # Telefon numarası tarama onay kutusu
        self.phone_scan_var = tk.BooleanVar()
        self.phone_checkbox = tk.Checkbutton(checkbox_frame, text="Telefon", variable=self.phone_scan_var)
        self.phone_checkbox.pack(side=tk.LEFT, padx=10)

        # E-posta adresi tarama onay kutusu
        self.email_scan_var = tk.BooleanVar()
        self.email_checkbox = tk.Checkbutton(checkbox_frame, text="Eposta", variable=self.email_scan_var)
        self.email_checkbox.pack(side=tk.LEFT, padx=10)

        # Kredi kartı tarama onay kutusu
        self.card_scan_var = tk.BooleanVar()
        self.card_checkbox = tk.Checkbutton(checkbox_frame, text="Kredi Kartı", variable=self.card_scan_var)
        self.card_checkbox.pack(side=tk.LEFT, padx=10)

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

        # Kopyalama engelleme işlevi
        self.result_text.bind("<Control-c>", lambda e: "break")
        self.result_text.bind("<Control-x>", lambda e: "break")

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

    def luhn_check(self, card_number):
        """Luhn algoritması ile kredi kartı numarasını doğrula"""
        card_number = card_number.replace('-', '').replace(' ', '')  # '-' ve boşluk karakterini kaldır
        num_sum = 0
        should_double = False

        for digit in reversed(card_number):
            d = int(digit)
            if should_double:
                d = d * 2
                if d > 9:
                    d -= 9
            num_sum += d
            should_double = not should_double

        return num_sum % 10 == 0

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

    def toggle_all_checkboxes(self):
        # "Tümü" seçildiğinde diğer onay kutularını seç veya kaldır
        state = self.all_selected_var.get()
        self.tc_scan_var.set(state)
        self.phone_scan_var.set(state)
        self.email_scan_var.set(state)
        self.card_scan_var.set(state)

    def show_readme(self):
        # Yeni bir pencere açılır ve içine "BeniOku" içeriği yerleştirilir
        readme_window = Toplevel(self.root)
        readme_window.title("BeniOku")

        # BeniOku içeriğini gösterecek bir metin kutusu
        text_box = Text(readme_window, height=15, width=60)
        text_box.pack(pady=10, padx=10)

        # Beni Oku içeriği
        text_box.insert(tk.END, """\
Kişisel Veri Keşif Programı v2.8
---------------------------------

Bu program, kullanıcıların belirli dosyalar içinde kişisel verileri tespit etmelerine yardımcı olmak amacıyla geliştirilmiştir. Kişisel veri türleri arasında TC Kimlik Numaraları, telefon numaraları, e-posta adresleri ve kredi kartı numaraları bulunmaktadır.

Programın Temel Özellikleri:
1. Kullanıcı, belirli bir klasörü seçerek bu klasör içinde bulunan .txt, .doc, .docx, .pdf, .xls, .xlsx, .csv dosyalarında kişisel verilerin taranmasını sağlayabilir.
2. Tarama esnasında bulunan kişisel veriler; dosya yolu, dosya adı ve veri türü ile birlikte ekranda gösterilir.
3. Tarama sonuçları CSV formatında dışa aktarılabilir. Ancak bu özellik lisanslı kullanıcılar için mevcuttur.
4. Lisans ve kurum adı girişi yaparak programı tam sürüm olarak kullanabilirsiniz.

Geliştirici Bilgisi:
Bu program BT Solutions tarafından geliştirilmiştir. Hata bildirimleri veya öneriler için lütfen acakaroglu@gmail.com adresi üzerinden bizimle iletişime geçin.

Not: Bu program, Kişisel Verilerin Korunması Kanunu'na (KVKK) uygun olarak geliştirilmiştir ve kişisel verilerin güvenliğini sağlamak amacıyla kullanılmalıdır. Kişisel verilerin güvenliği ve doğru kullanımından kullanıcılar sorumludur.
""")
        text_box.config(state=tk.DISABLED)

    def select_folder(self):
        self.selected_folder = filedialog.askdirectory()
        if self.selected_folder:
            self.folder_label.config(text=f"Taranan Klasör: {self.selected_folder}")
        else:
            messagebox.showwarning("Uyarı", "Lütfen bir klasör seçin!")

    def start_scan(self):
        # Tarama başlatılmadan önce progress bar, yüzde ve özet kısmını sıfırla
        self.reset_progress()

        if not self.selected_folder:  # Seçilen klasör yoksa
            messagebox.showwarning("Uyarı", "Lütfen bir klasör seçin!")
            return

        self.result_text.delete(1.0, tk.END)  # Önceki sonuçları temizle
        self.scan_results.clear()  # Önceki tarama sonuçlarını temizle
        self.file_count = 0  # Bulunan dosya sayısını
        self.tc_count = 0  # T.C. kimlik sayısı
        self.phone_count = 0  # Telefon sayısı
        self.email_count = 0  # E-posta sayısı
        self.card_count = 0  # Kredi kartı sayısı
        self.scan_folder(self.selected_folder)

        if not self.scan_results:  # Tarama sonuçları yoksa
            self.result_text.insert(tk.END, "Sonuç bulunamadı.\n")
        else:
            self.export_button.config(state=tk.NORMAL)

        self.summary_label.config(
            text=f"Bulunan Kişisel Veri Dosyaları : {self.file_count}\n"
                 f"T.C. Kimlik Numarası: {self.tc_count}\n"
                 f"Telefon Numarası: {self.phone_count}\n"
                 f"E-posta Adresi: {self.email_count}\n"
                 f"Kredi Kartı Numarası: {self.card_count}"
        )

    def reset_progress(self):
        """Progress bar, yüzde ve sonuçları sıfırla."""
        self.progress_bar['value'] = 0
        self.progress_percentage_label.config(text="0%")
        self.summary_label.config(text="")
        self.export_button.config(state=tk.DISABLED)

    def scan_folder(self, folder):
        file_paths = []
        for root, dirs, files in os.walk(folder):
            for file in files:
                file_path = os.path.join(root, file)
                file_paths.append(file_path)

        # Progress bar'ı dosya sayısına göre ayarla
        self.progress_bar['maximum'] = len(file_paths)

        for i, file_path in enumerate(file_paths):
            self.scan_file(file_path)
            self.progress_bar['value'] += 1  # Her dosya işlendikçe progress bar'ı güncelle
            # Yüzdeyi hesapla ve göster
            percentage = int((self.progress_bar['value'] / len(file_paths)) * 100)
            self.progress_percentage_label.config(text=f"{percentage}%")
            self.root.update_idletasks()  # GUI'yi güncelle

    def scan_file(self, file_path):
        try:
            if file_path.endswith(('.txt', '.xls', '.xlsx', '.pdf', '.csv', '.doc', '.docx')):
                self.file_count += 1  # Bulunan dosya sayısını artır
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
                    content = docx2txt.process(file_path)  # DOCX dosyalarını okumak için
                elif file_path.endswith('.doc'):
                    content = self.read_doc(file_path)  # DOC dosyalarını pywin32 ile okuyoruz

                self.scan_content(content, file_path)

        except Exception as e:
            print(f"Hata: {e}")

    def read_doc(self, file_path):
        # DOC dosyası için Word uygulaması kullanarak içeriği al
        try:
            pythoncom.CoInitialize()  # Windows işlemi başlat
            word = Dispatch("Word.Application")
            doc = word.Documents.Open(file_path)
            doc_content = doc.Content.Text
            doc.Close()
            word.Quit()
            return doc_content
        except Exception as e:
            print(f"Doc dosyası okunurken hata oluştu: {e}")
            return ""

    def scan_content(self, content, file_path):
        # Kredi kartı numarası için Luhn algoritması ile kontrol
        found_card_numbers = set()  # Kredi kartı numaralarını kaydet
        if self.card_scan_var.get():
            potential_cards = re.findall(r'\b(?:\d{4}[- ]?){3}\d{4}\b', content)  # Potansiyel kredi kartı numaralarını bul
            for card_number in potential_cards:
                if self.luhn_check(card_number):
                    self.card_count += 1
                    found_card_numbers.add(card_number)
                    result_line = f"Dosya Yolu: {file_path}\nDosya Adı: {os.path.basename(file_path)}\nBulunan Kredi Kartı Numarası: {card_number}\n-------------------------------\n"
                    self.result_text.insert(tk.END, result_line)
                    self.scan_results.append((file_path, os.path.basename(file_path), 'Kredi Kartı', card_number))

        # Telefon numarası için sabit ve cep telefonu regex'leri
        if self.phone_scan_var.get():
            phone_numbers = fixed_phone_regex.findall(content) + mobile_phone_regex.findall(content)
            if phone_numbers:
                self.phone_count += len(phone_numbers)
                for phone_number in phone_numbers:
                    full_number = ''.join(phone_number)  # Telefon numarasının parçalarını birleştir
                    result_line = f"Dosya Yolu: {file_path}\nDosya Adı: {os.path.basename(file_path)}\nBulunan Telefon Numarası: {full_number}\n-------------------------------\n"
                    self.result_text.insert(tk.END, result_line)
                    self.scan_results.append((file_path, os.path.basename(file_path), 'Telefon Numarası', full_number))

        # T.C. kimlik numarası için algoritma
        if self.tc_scan_var.get():
            tc_numbers = re.findall(r'\b\d{11}\b', content)
            for tc_number in tc_numbers:
                if self.tckimlikno_dogrulama(tc_number):
                    self.tc_count += 1
                    result_line = f"Dosya Yolu: {file_path}\nDosya Adı: {os.path.basename(file_path)}\nBulunan T.C. Kimlik Numarası: {tc_number}\n-------------------------------\n"
                    self.result_text.insert(tk.END, result_line)
                    self.scan_results.append((file_path, os.path.basename(file_path), 'T.C. Kimlik Numarası', tc_number))

        # E-posta adresi için derlenmiş regex
        if self.email_scan_var.get():
            email_addresses = email_regex.findall(content)
            if email_addresses:
                self.email_count += len(email_addresses)
                for email in email_addresses:
                    result_line = f"Dosya Yolu: {file_path}\nDosya Adı: {os.path.basename(file_path)}\nBulunan E-posta Adresi: {email}\n-------------------------------\n"
                    self.result_text.insert(tk.END, result_line)
                    self.scan_results.append((file_path, os.path.basename(file_path), 'E-posta', email))

    def export_results(self):
        if not self.is_licensed:
            messagebox.showwarning("Lisans Gerekli", "CSV'ye veri aktarmak için geçerli bir lisans girilmelidir.")
            return

        # Sonuçları CSV dosyasına dışa aktarma
        export_path = filedialog.asksaveasfilename(defaultextension=".csv", filetypes=[("CSV files", "*.csv")])
        if not export_path:
            return  # Kullanıcı dosya seçmezse işlemi iptal et

        try:
            # UTF-8 kodlamasıyla CSV dosyasına yazma işlemi
            with open(export_path, mode='w', newline='', encoding='utf-8') as file:
                writer = csv.writer(file)
                # Başlık satırını yazıyoruz
                writer.writerow(["Dosya Yolu", "Dosya Adı", "Veri Türü", "Bulunan Veri"])
                for result in self.scan_results:
                    writer.writerow(result)

            messagebox.showinfo("Başarılı", "Sonuçlar başarıyla dışa aktarıldı.")
            self.clear_results()  # Sonuçları temizle
        except Exception as e:
            messagebox.showerror("Hata", f"Sonuçlar dışa aktarılırken bir hata oluştu: {e}")

    def clear_results(self):
        self.result_text.delete(1.0, tk.END)
        self.scan_results.clear()  # Tarama sonuçlarını temizle
        self.summary_label.config(text="")
        self.export_button.config(state=tk.DISABLED)  # Dışa aktar butonunu devre dışı bırak


if __name__ == "__main__":
    root = tk.Tk()
    app = PersonalDataScanner(root)
    root.mainloop()

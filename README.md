# Personal Data Scanner

Klasörlerdeki dosyaları tarayarak kişisel veri içerenleri tespit eden, KVKK veri keşfi (data discovery) çalışmaları için hazırlanmış masaüstü aracı. Sonuçlar CSV olarak dışa aktarılır.

A desktop tool that scans folders for files containing personal data, built for KVKK/GDPR data discovery work. Results are exported to CSV.

## Özellikler

- Klasörü özyinelemeli tarar (`os.walk`)
- Desteklenen formatlar: `.txt`, `.csv`, `.xls`, `.xlsx`, `.pdf`, `.doc`, `.docx`
- Tkinter arayüzü, ilerleme çubuğu ve yüzde göstergesi
- Bulguları dosya yolu ile birlikte CSV'ye yazar
- Dosyalar bulunduğunuz makinede yerel olarak işlenir

## Kurulum

Gereksinimler: Python 3.9+, Windows (`.doc` okumak için Word COM arayüzü kullanılır; Microsoft Word kurulu olmalıdır).

```bash
git clone https://github.com/<kullanici>/<repo>.git
cd <repo>
pip install pandas openpyxl xlrd pdfplumber docx2txt pywin32
```

## Kullanım

```bash
python personal_data_scanner.py
```

1. Taranacak klasörü seçin.
2. Aranacak veri türlerini işaretleyin.
3. Taramayı başlatın, ilerleme çubuğundan takip edin.
4. Sonuçları CSV olarak kaydedin.

## Bilinen sınırlar

- Tespit regex tabanlıdır. Yanlış pozitif ve yanlış negatif üretebilir; sonuçlar elle doğrulanmalıdır.
- Taranmış (görüntü) PDF'ler için OCR yoktur, bu dosyalardan metin çıkmaz.
- `.doc` desteği yalnızca Windows ve kurulu Word ile çalışır.
- Çok iş parçacıklı tarama bu iş yükünde (disk I/O ve ayrıştırma) hız kazandırmadı, bu nedenle varsayılan değildir.

## Güvenlik notu

Araç kişisel veri içeren dosyaları okur. Çıktı CSV'leri de kişisel veri barındırabilir; erişimi kısıtlayın ve işiniz bitince güvenli biçimde silin. Bu repoya gerçek veri içeren örnek dosya eklemeyin.

## Yasal uyarı

Bu araç hukuki danışmanlık değildir ve KVKK uyumluluğunu tek başına sağlamaz. Bulgular, veri sorumlusunun kendi değerlendirmesiyle birlikte kullanılmalıdır.

## Lisans

[MIT](LICENSE)

## Katkı

Pull request ve issue'lar açıktır.

# Personal Data Scanner

Klasörlerdeki dosyaları tarayarak kişisel veri içerenleri tespit eden, KVKK veri keşfi (data discovery) çalışmaları için hazırlanmış masaüstü aracı. Sonuçlar ekranda listelenir ve CSV olarak dışa aktarılır.

A desktop tool that scans folders for files containing personal data, built for KVKK/GDPR data discovery work. Findings are listed on screen and exportable to CSV.

## Özellikler

- Seçilen klasörü özyinelemeli tarar
- Desteklenen dosya türleri: `.txt`, `.csv`, `.xls`, `.xlsx`, `.pdf`, `.doc`, `.docx`
- Tespit edilen veri türleri (istenenler işaretlenebilir):
  - TC Kimlik numarası
  - Telefon numarası
  - E-posta adresi
  - Kredi kartı numarası
- Her bulgu için dosya yolu, dosya adı ve veri türü gösterilir
- Tkinter arayüzü, ilerleme çubuğu ve yüzde göstergesi
- Sonuçları CSV olarak dışa aktarır (lisans anahtarı gerektirir, aşağıya bakın)
- Kurum adı girilebilir, ekranda başlıkta gösterilir
- Dosyalar çalıştırdığınız makinede işlenir

## Kurulum

Gereksinimler: Python 3.9+ ve Windows (`.doc` okumak için Word COM arayüzü kullanılır, Microsoft Word kurulu olmalıdır).

```bash
git clone https://github.com/<kullanici>/<repo>.git
cd <repo>
pip install pandas openpyxl xlrd pdfplumber docx2txt pywin32
```

## Kullanım

```bash
python personal_data_scanner.py
```

1. "Klasör Seç" ile taranacak klasörü seçin.
2. Aranacak veri türlerini işaretleyin.
3. "Tarama Başlat" ile taramayı başlatın.
4. Sonuçları ekranda inceleyin. CSV'ye aktarmak için "Lisans" butonundan anahtarı girin.

## Bilinen sınırlar

- Tespit regex tabanlıdır. Yanlış pozitif ve yanlış negatif üretebilir; bulgular elle doğrulanmalıdır.
- Taranmış (görüntü) PDF'lerde OCR yoktur, bu dosyalardan metin çıkmaz.
- `.doc` desteği yalnızca Windows ve kurulu Word ile çalışır.
- Çok iş parçacıklı tarama bu iş yükünde hız kazandırmadı, aksine yavaşlattı; bu yüzden kullanılmıyor.

## Güvenlik notu

Araç kişisel veri içeren dosyaları okur. Üretilen CSV'ler de kişisel veri barındırabilir; erişimi kısıtlayın ve işiniz bitince güvenli biçimde silin. Bu repoya gerçek veri içeren örnek dosya eklemeyin.

## Yasal uyarı

Bu araç hukuki danışmanlık değildir ve KVKK uyumluluğunu tek başına sağlamaz. Bulgular, veri sorumlusunun kendi değerlendirmesiyle birlikte kullanılmalıdır. Yazılım "olduğu gibi" sunulur, garanti verilmez.

## Lisanslama

| | Lisanssız | Lisanslı |
|---|---|---|
| Klasör tarama ve ekranda sonuç | ✓ | ✓ |
| Veri türü seçimi | ✓ | ✓ |
| CSV'ye dışa aktarma | | ✓ |
| Gelişmiş özellikler | | ✓ |

Denemek için uygulamada "Lisans" butonuna basıp aşağıdaki deneme anahtarını girebilirsiniz:

```
BT-2026-MK-001
```

Anahtar biçimi `BT-<yıl>-MK-<üç haneli numara>` şeklindedir ve yıl her takvim yılında değişir. Ticari kullanım ve toplu anahtar için issue açın veya iletişime geçin.

Kaynak kod [MIT](LICENSE) lisanslıdır.

## İletişim ve katkı

Hata bildirimi ve öneriler için issue açın. Pull request'ler açıktır.

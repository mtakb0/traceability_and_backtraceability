# İzlenebilirlik ve Geri İzlenebilirlik Aracı

Excel'de tutulan izlenebilirlik tablolarını temizleyip kaynak → hedef düzenine çeviren PyQt5 masaüstü uygulaması.

Bu tablolarda bir satır kaynak olarak tek bir kayıt yerine başka bir grubu gösterebilir (`"G1"` gibi). O grup da başka bir gruba bağlı olabilir. Araç bu zinciri takip eder, gerçek kaynak kayıtlarını bulur ve tabloyu kaynağa göre sıralı yeni bir Excel dosyası olarak kaydeder. Orijinal dosyadan ayrı bir çıktı dosyası oluşturulur.

## Örnek

**Girdi**

| Grup | Gereksinim | Ad | Kaynak |
|------|------------|----|--------|
| G1 | R1 | a | 10 |
| G1 | R2 | b | 20 |
| G2 | R3 | x | "G1" |
| G3 | R4 | y | "G2" |

**Çıktı** (kaynak: `D`, hedef: `B`, bağlı sütunlar: `C` ve `D`, grup sütunu: `A`)

| Ad | Kaynak | Gereksinim | Grup |
|----|--------|------------|------|
| a | 10 | R1 | G1 |
| a | 10 | R3 | G2 |
| a | 10 | R4 | G3 |
| b | 20 | R2 | G1 |
| b | 20 | R3 | G2 |
| b | 20 | R4 | G3 |

`G3 → G2 → G1` zinciri çözüldüğü için 10 ve 20 numaralı kaynakların hangi gereksinimlere bağlı olduğu doğrudan görülür.

## Özellikler

- **Zincirleme referans çözme:** Tırnak içindeki grup referanslarını özyinelemeli olarak açar. Döngüsel referanslara karşı ziyaret kontrolü ve derinlik sınırı (15) vardır.
- **Birleştirilmiş hücreleri doldurma:** Seçilen sütunlardaki boş hücreleri üstteki değerle doldurur.
- **Kelimeye göre satır silme:** Belirtilen sütunda belirtilen kelimeyi içeren satırları siler, büyük/küçük harf ayırmaz.
- **Bağlı sütunlar:** Birbirine ait iki sütunu (ör. ad ve numara) yan yana tutar.
- **Sütun çıkarma ve tekrar temizleme:** İstenmeyen sütunları ve birebir aynı satırları kaldırır.
- **Birleştir ve ortala:** Çıktıda art arda gelen aynı kaynak değerlerini tek hücrede birleştirir.
- **İşlem günlüğü:** Her adımda kaç satırın değiştiğini ekranda gösterir.

Sütunlar başlık adıyla değil Excel harfiyle (`A`, `B`, `C`...) seçilir. Bu sayede araç farklı başlıklara sahip tablolarda da çalışır.

## Kurulum

Python 3 gerekir.

```bash
pip install PyQt5 pandas openpyxl
python arayuz.py
```

## Kullanım

1. Excel dosyasını ve sayfayı seç, başlıkların kaçıncı satırda olduğunu gir.
2. Kaynak ve hedef sütunların harflerini yaz (zorunlu).
3. Tablona uyan seçenekleri işaretle.
4. **ÇALIŞTIR**'a bas. Çıktı varsayılan olarak masaüstüne `temiz_veri.xlsx` adıyla kaydedilir.

## İşlem Sırası

1. Okuma ve hücre başı/sonu boşluklarını temizleme
2. Birleştirilmiş hücreleri doldurma
3. Kelimeye göre satır silme
4. Grup referanslarını çözme
5. Kaynağa göre sıralama ve sütunları düzenleme
6. Sütun çıkarma ve tekrar temizleme
7. Kaydetme, birleştirme ve ortalama

## Bilinen Sınırlamalar

- Yalnızca `.xlsx` dosyalarıyla çalışır; `.xls` dosyalarını önce dönüştürmek gerekir.
- Referans verilen grup bulunamazsa o satır çıktıya eklenmez. Günlükte "0 kayıt bulundu" olarak görünür.
- Bir hücrede hem değer hem referans varsa (`30, "G1"`) yalnızca referans işlenir.
- Grup adları sayı olarak kayıtlıysa (`101`) referanslarla eşleşmez, metin olmaları gerekir.
- Kaynak sütunu çıktıdan çıkarılırken "birleştir ve ortala" kullanılamaz.
- Aynı adda bir çıktı dosyası varsa üzerine yazılır.

## Teknolojiler

Python · PyQt5 · pandas · openpyxl

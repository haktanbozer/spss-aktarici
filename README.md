# SPSS Aktarıcı

Excel ve CSV dosyalarını SPSS'e etiketleriyle birlikte aktaran, Türkçe Windows programı.
Değişken adlarını düzeltir, yazı cevapları koda çevirir ve hazır SPSS syntax'ı üretir.

*A small offline Windows tool that turns Excel/CSV files into labelled SPSS syntax, with full Turkish character support.*

![Ana pencere](docs/ekran.png)

## Ne yapar?

- `.xlsx`, `.xls` ve `.csv` okur. Bilgisayarda Excel kurulu olması gerekmez.
- `VARIABLE LABELS`, `VALUE LABELS` ve `VARIABLE LEVEL` komutlarını yazar.
- Yazı cevapları kodlar: `Kadın / Erkek` → `1 / 2`. Likert ve eğitim düzeyi gibi yaygın ölçeklerin sırasını bilir.
- Dosyada **kod kitabı** sayfası varsa etiketleri oradan alır; başka bir Excel'deki kod kitabı da seçilebilir.
- Başlık satırını, CSV ayırıcısını, karakter kodlamasını ve ondalık işaretini kendisi bulur.
- Kişisel veri olabilecek sütunları işaretler (KVKK). Bunları çıkarabilir ya da takma kodla değiştirebilirsin.
- İnternete bağlanmaz, kaynak dosyayı değiştirmez, kurulum istemez.

## Kullanım

1. `SpssAktarici.exe` dosyasını aç, Excel dosyanı pencereye sürükle.
2. Tablodaki ad, etiket, tür ve ölçüm düzeylerini kontrol et. Alttaki **Kontrol et** sekmesini oku.
3. SPSS sürümünü seç, **SPSS için kaydet** de. Aynı klasöre iki dosya yazılır:
   - `..._kodlu.xlsx`: kodlanmış veri
   - `..._syntax.sps`: SPSS komutları
4. `.sps` dosyasını SPSS'te aç, **Run > All** de.

`_kodlu.xlsx` dosyasını taşırsan syntax'taki `/FILE=` yolunu da değiştir.
Denemek için: [`ornek/anket.xlsx`](ornek/anket.xlsx) (uydurma veri).

### Üretilen syntax

```spss
VARIABLE LABELS
  cinsiyet 'Cinsiyet'
  /ogrenim_durumu 'Öğrenim Durumu'.

VALUE LABELS
  cinsiyet
    1 'Kadın'
    2 'Erkek'.

VARIABLE LEVEL
  cinsiyet (NOMINAL)
  /ogrenim_durumu (ORDINAL).

EXECUTE.
```

### Kod kitabı biçimi

Sayfa adında "Kod Kitabı" geçmeli, sütunlar şöyle olmalı (hepsi zorunlu değil):

| Değişken Adı | SPSS Tipi | Ölçek | Değişken Etiketi | Değer Kodları |
|---|---|---|---|---|
| Cinsiyet | Numeric | Nominal | Katılımcının cinsiyeti | 1 = Kadın; 2 = Erkek |

## Uyumluluk

| | Hedef | Denenen |
|---|---|---|
| Windows | XP - 11 (32 bit exe, 64 bit Windows'ta da çalışır) | Windows 11, Wine |
| SPSS | 20 (Windows-1254), 21 - 32 (UTF-8) | Etiket komutları PSPP'de |

Eski Windows sürümlerinde ve farklı SPSS sürümlerinde deneyenlerin geri bildirimi işe yarar.

## Bilinen sınırlar

- Doğrudan `.sav` yazmaz. SPSS'te Run > All'dan sonra **File > Save As** ile kaydedebilirsin.
- Kod kitabı yoksa ölçüm düzeyleri tahmindir, kontrol edilmelidir.
- KVKK taraması başlığa ve biçime bakar; kaçırdığı sütun olabilir.
- Takma kod anonimleştirme değildir, kaynak dosyayla eşleştirilebilir.
- Düzenlemeler proje olarak saklanmaz.

## Derleme

[Lazarus](https://www.lazarus-ide.org/) ile `src/SpssAktarici.lpi` dosyasını açıp derle. Ek paket gerekmez.

Komut satırı sürümü için Free Pascal yeterli:

```sh
./derle.sh                      # Linux, build/linux/spssaktar
build/linux/spssaktar --yardim
```

Testler (Python 3, `openpyxl` ve `xlwt` gerekir; PSPP ve LibreOffice varsa onlarla da dener):

```sh
pip install openpyxl xlwt
python3 tests/test_aktar.py
```

| Dosya | Görevi |
|---|---|
| `src/mainform.pas` | Pencere |
| `src/ssanalyze.pas` | Sütun türü, kodlama ve ölçüm düzeyi |
| `src/sscodebook.pas` | Kod kitabı okuma |
| `src/sskvkk.pas` | Kişisel veri taraması |
| `src/sssyntax.pas` | Syntax üretimi |
| `src/ssreadxlsx.pas`, `ssreadxls.pas`, `ssreadcsv.pas` | Dosya okuyucular |

## Not

SPSS, IBM'in tescilli markasıdır. Bu proje IBM ile ilişkili değildir.

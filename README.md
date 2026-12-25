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

## İndirme

[**Releases**](https://github.com/haktanbozer/spss-aktarici/releases/latest) sayfasından `SpssAktarici.zip` dosyasını indir, sağ tıklayıp **Tümünü ayıkla** de ve `SpssAktarici.exe` dosyasını aç. Kurulum yoktur.

Program imzasız olduğu için Windows uyarı verebilir: **Ek bilgi > Yine de çalıştır**.

## Hızlı başlangıç

1. Excel ya da CSV dosyanı pencereye sürükle.
2. **Kontrol et** sekmesindeki uyarıları oku, gerekiyorsa tabloyu düzelt.
3. SPSS sürümünü seç, **SPSS için kaydet** de.
4. **SPSS'te aç** düğmesine bas, SPSS'te **Run > All** de.

Denemek için: [`ornek/anket.xlsx`](ornek/anket.xlsx) (uydurma veri).

## Kullanım rehberi

### 1. Dosyayı aç

Üst satırda şunlar var:

| Alan | Ne işe yarar? |
|---|---|
| **Sayfa** | Excel'de birden çok sayfa varsa verinin olduğu sayfa |
| **Başlık satırı** | Sütun adlarının olduğu satır. Program kendisi bulur, yanlışsa değiştir |
| **SPSS sürümü** | SPSS 20 ise `20`, daha yeniyse `21 - 32`. Yanlış seçilirse Türkçe harfler bozulabilir |
| **Syntax veriyi de açsın** | İşaretliyse `.sps` dosyası veriyi kendisi açar |
| **KVKK işlem raporu yaz** | Hangi sütuna ne yapıldığını yazan bir metin dosyası da oluşturur |
| **Kod kitabı seç** | Etiketleri başka bir Excel dosyasındaki kod kitabından alır |

### 2. Sütunları düzelt

Soldaki tabloda her satır bir SPSS değişkenidir. Hücreye tıklayıp değiştirebilirsin.

- **SPSS adı:** Kurala uymayan ad kendiliğinden düzeltilir (`Öğrenim Durumu` → `ogrenim_durumu`).
- **Etiket:** SPSS çıktılarında görünecek açıklama.
- **Tür:** `Kodlu` yazı cevapları sayıya çevirir, `Metin` olduğu gibi bırakır. `66,649 (2025)` gibi yazılarda `Sayı` seçersen sayı alınır; "10.000 üstü" gibi kesin olmayanlar boş kalır.
- **Ölçüm:** Nominal (sırasız grup), Ordinal (sıralı grup), Scale (miktar, puan).
- **İşlem:** `Al`, `Çıkar` ya da `Takma kod` (değerin yerine `K00001` gibi bir kod yazar).

### 3. Kodları ve etiketleri yaz

Soldan bir sütun seçince sağda kodları görünür.

- Verin zaten `1, 2, 3` ise anlamlarını **Etiket** sütununa yaz.
- İki cevabı birleştirmek için ikisine aynı kodu ver (`Aydın` ve `Aydin` gibi).
- Anket maddelerinin hepsi aynı ölçeği kullanıyorsa birini doldur, **Etiketleri başka sütunlara uygula** de.

### 4. Kontrol et

- **Kontrol et:** Programın emin olamadığı yerler. Kaydetmeden önce oku.
- **Syntax:** Oluşacak komutlar.
- **SPSS'e gidecek veri:** İlk 50 satır.

### 5. Kaydet ve SPSS'te çalıştır

Aynı klasöre iki dosya yazılır. Kaydet penceresi yalnızca `.sps` dosyasını gösterir, ikisi de oluşur:

- `..._kodlu.xlsx`: kodlanmış veri
- `..._syntax.sps`: SPSS komutları

`.sps` dosyasını SPSS'te aç, **Run > All** de. Sonra **File > Save As** ile `.sav` olarak kaydedebilirsin.

### Sorun çıkarsa

| Sorun | Çözüm |
|---|---|
| SPSS veri dosyasını bulamıyor | `_kodlu.xlsx` taşınmış. Eski yerine koy ya da syntax'taki `/FILE=` yolunu düzelt |
| Türkçe harfler bozuk | **SPSS sürümü** seçimini kontrol edip yeniden kaydet |
| "Dosya yazılamadı" | Dosya Excel'de veya SPSS'te açık. Kapatıp yeniden dene |
| "Parola korumalı" | Excel'de parolayı kaldırıp yeniden kaydet |
| Sayılar metin görünüyor | Sütunda yazı içeren hücre var. **Kontrol et** ilk hatalı satırı söyler |
| Sütunlar `degisken_1` diye geliyor | **Başlık satırı** yanlış |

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
| SPSS | 20 (Windows-1254), 21 - 32 (UTF-8) | Windows 11'de SPSS, ayrıca PSPP |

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

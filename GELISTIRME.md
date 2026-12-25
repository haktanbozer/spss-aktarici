# Geliştirme

## Gerekenler

| Araç | Sürüm | Ne için? |
|---|---|---|
| [Lazarus](https://www.lazarus-ide.org/) | 3.0 ile derlendi | Pencereli program |
| Free Pascal | 3.2.2 | Derleyici, Lazarus ile gelir |
| Python 3, `openpyxl`, `xlwt` | | Testler |
| PSPP, LibreOffice | isteğe bağlı | Ek testler |

Ek Lazarus paketi gerekmez.

## Derleme

**Windows:** `src/SpssAktarici.lpi` dosyasını Lazarus'ta aç, *Çalıştır > Oluştur*. Çıktı `build/win32/` klasörüne yazılır. Eski Windows'larda da çalışması için 32 bit Lazarus kullan.

**Komut satırı sürümü (Linux):**

```sh
./derle.sh
```

**Linux'tan Windows'a:** `i386-win32` hedefli bir Free Pascal çapraz derleyicisi gerekir (FPC kaynağında `make crossall crossinstall CPU_TARGET=i386 OS_TARGET=win32`).

```sh
PPC386=/yol/ppcross386 FPC386_UNITS=/yol/units/i386-win32 ./derle.sh win32
lazbuild --compiler=/yol/ppcross386 --cpu=i386 --os=win32 --ws=win32 src/SpssAktarici.lpi
```

`lazbuild` için derleyicinin birim yolları `fpc.cfg` içinde tanımlı olmalıdır.

## Testler

```sh
pip install openpyxl xlwt
python3 tests/test_aktar.py                                    # hepsi
python3 tests/test_aktar.py build/linux/spssaktar Details      # bir bölüm
python3 tests/test_aktar.py wine build/win32/spssaktar.exe     # Windows sürümü
```

Testler örnek dosya üretir, programı çalıştırır ve çıkan veriyi hücre hücre karşılaştırır.

## Kod yapısı

```
dosya -> ssload -> ssreadxlsx / ssreadxls / ssreadcsv -> TSheet (sssheet)
      -> ssanalyze (TAnalysis, TVariable) <- sscodebook, sskvkk
      -> ssexport -> sssyntax (.sps) + sswritexlsx (_kodlu.xlsx)
```

`mainform.pas` (pencere) ve `spssaktar.lpr` (komut satırı) aynı çekirdeği kullanır. Pencere kodla kurulur, `.lfm` dosyası yoktur.

## Dikkat edilecekler

- Bütün metinler UTF-8'dir ve kaynakta `{$codepage utf8}` vardır. Bu yüzden `#$EF` gibi sabitler bayt değil harf sayılır; ikili karşılaştırmada `StartsWithBytes` kullan.
- `I/ı` ve `İ/i` için `sstext` işlevlerini kullan, `LowerCase` Türkçe harfleri yanlış çevirir.
- Etiket sınırları (256 ve 120) karakter değil bayttır.
- Emin olunamayan yerde değer uydurma; olduğu gibi bırakıp uyarı ver.
- Uyarılara ve hata iletilerine kişisel veri yazma.
- Gerçek anket verisini depoya koyma. `.gitignore` veri dosyalarını engeller.

## Yeni sürüm çıkarma

1. Sürümü `src/SpssAktarici.lpi` ve `src/mainform.pas` (`AppVersion`) içinde değiştir.
2. `CHANGELOG.md` dosyasını güncelle, testleri çalıştır.
3. `vX.Y.Z` etiketini oluştur.
4. Zip'e exe ile birlikte `LICENSE` ve `lisanslar/` klasörünü de koy, GitHub Releases'a ekle.

## Katkı

Hata bildirirken Windows ve SPSS sürümünü, **Kontrol et** sekmesindeki uyarıları ve mümkünse uydurma veriyle küçük bir örnek dosyayı ekle. Kişisel veri içeren dosya gönderme.

# Üçüncü taraf lisansları

SPSS Aktarıcı'nın kendi kodu [MIT](../LICENSE) lisanslıdır. `SpssAktarici.exe` içine şu kütüphaneler statik olarak bağlanır:

| Bileşen | Ne için? | Lisans | Kaynak |
|---|---|---|---|
| Free Pascal RTL ve FCL 3.2.2 | Çalışma zamanı, zip ve XML | LGPL + bağlama istisnası ([metin](FreePascal-COPYING.FPC.txt), [LGPL](LGPL-2.1.txt)) | [gitlab.com/freepascal.org/fpc/source](https://gitlab.com/freepascal.org/fpc/source) |
| Lazarus LCL ve LazUtils 3.0 | Pencere | LGPL + bağlama istisnası ([metin](Lazarus-COPYING.modifiedLGPL.txt), [LGPL](LGPL-2.1.txt)) | [gitlab.com/freepascal.org/lazarus/lazarus](https://gitlab.com/freepascal.org/lazarus/lazarus) |
| PasZLib (zlib) | `.xlsx` sıkıştırma | [zlib](PasZLib.txt) | Free Pascal ile gelir |
| PasJPEG (IJG) | LCL'nin görüntü desteği | [IJG / zlib benzeri](PasJPEG.txt) | Free Pascal ile gelir |

Bağlama istisnası, bu kütüphaneleri kullanan programın kendi lisansıyla dağıtılmasına izin verir. Kütüphaneler değiştirilmeden kullanılmıştır.

This software is based in part on the work of the Independent JPEG Group.

Testlerde kullanılan openpyxl, xlwt, PSPP ve LibreOffice programla birlikte dağıtılmaz.

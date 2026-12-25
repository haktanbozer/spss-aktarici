"""Uçtan uca testler: örnek dosya üretir, programı çalıştırır, çıktıyı denetler.

    PYTHONPATH=<xlwt klasörü> python3 tests/test_aktar.py [program yolu...] [Main|Details]
Gerekenler: openpyxl, xlwt. PSPP kuruluysa üretilen syntax orada da çalıştırılır.
"""
import datetime as dt
import os
import re
import shutil
import subprocess
import sys
import tempfile
import unittest

import openpyxl
import xlwt

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ONLY = [a for a in sys.argv[1:] if a.startswith("Main") or a.startswith("Details")]
CMD = [a for a in sys.argv[1:] if a not in ONLY] or [os.path.join(ROOT, "build/linux/spssaktar")]
WINE = "wine" in CMD[0]
sys.argv = sys.argv[:1] + ONLY

HEADER = ["Ad Soyad", "Cinsiyet", "Öğrenim Durumu", "Yaş", "Medeni Durum",
          "1. Kendimi 'mutlu' hissediyorum", "2. Geleceğe umutla bakarım",
          "Doğum Tarihi", "Boş Sütun", "Not"]
AGREE = ["Kesinlikle katılmıyorum", "Katılmıyorum", "Kararsızım", "Katılıyorum",
         "Kesinlikle katılıyorum"]


def rows(n=40):
    out = []
    for i in range(n):
        out.append([
            f"Şükrü Iğdır {i}", ["Kadın", "Erkek", "KADIN ", "erkek"][i % 4],
            ["Lise", "Lisans", "Doktora"][i % 3], 18 + i, 1 + i % 3,
            AGREE[i % 5], AGREE[(i * 2) % 4], dt.date(1990, 1, 1) + dt.timedelta(i * 40),
            None, 50.5 + i])
    return out


class Base(unittest.TestCase):
    def setUp(self):
        self.dir = tempfile.mkdtemp(prefix="öğrenci işi ")
        self.addCleanup(shutil.rmtree, self.dir)

    def xlsx(self, table, name="anket.xlsx", title="Sayfa1"):
        wb = openpyxl.Workbook()
        wb.active.title = title
        for r in table:
            wb.active.append(r)
        path = os.path.join(self.dir, name)
        wb.save(path)
        return path

    def write(self, data, name="anket.csv"):
        path = os.path.join(self.dir, name)
        with open(path, "wb") as f:
            f.write(data)
        return path

    def run_app(self, path, *args, ok=True):
        given = "Z:" + path.replace("/", "\\") if WINE else path
        # tek argüman Windows'ta etkileşimli kip demek; testte hep seçenek verilir
        p = subprocess.run([*CMD, given, "--spss", "27", *args], capture_output=True, timeout=60)
        out = p.stdout.decode("utf-8", "replace")
        self.assertEqual(p.returncode == 0, ok, out + p.stderr.decode("utf-8", "replace"))
        if not ok:
            return out
        base = os.path.splitext(path)[0]
        with open(base + "_syntax.sps", "rb") as f:
            raw = f.read()
        ws = openpyxl.load_workbook(base + "_kodlu.xlsx").active
        return out, raw, [list(r) for r in ws.iter_rows(values_only=True)]


class Main(Base):
    def check_main(self, path):
        out, raw, data = self.run_app(path)
        self.assertTrue(raw.startswith(b"\xef\xbb\xbf* Encoding: UTF-8."))
        s = raw.decode("utf-8-sig")
        self.assertNotIn("\n", s.replace("\r\n", ""))
        self.assertEqual(data[0], ["ad_soyad", "cinsiyet", "ogrenim_durumu", "yas",
                                   "medeni_durum", "s1_kendimi_mutlu_hissediyorum",
                                   "s2_gelecege_umutla_bakarim", "dogum_tarihi", "not_1"])
        self.assertEqual(len(data), 41)
        for i, (got, src) in enumerate(zip(data[1:], rows())):
            self.assertEqual(got[0], src[0])
            self.assertEqual(got[1], 1 + i % 2)
            self.assertEqual(got[2], [5, 7, 9][i % 3])
            self.assertEqual(got[3], src[3])
            self.assertEqual(got[5], AGREE.index(src[5]) + 1)
            self.assertEqual(got[6], AGREE.index(src[6]) + 1)
            self.assertEqual(got[7].date(), src[7])
            self.assertEqual(got[8], src[9])
        self.assertIn("ogrenim_durumu 'Öğrenim Durumu'", s)
        self.assertIn("'1. Kendimi ''mutlu'' hissediyorum'", s)
        self.assertRegex(s, r"cinsiyet\r\n    1 'Kadın'\r\n    2 'Erkek'")
        self.assertIn("s1_kendimi_mutlu_hissediyorum s2_gelecege_umutla_bakarim\r\n    1 'Kes", s)
        self.assertIn("* VALUE LABELS medeni_durum 1 '...' 2 '...' 3 '...'.", s)
        self.assertRegex(s, r"yas dogum_tarihi not_1 \(SCALE\)")
        self.assertIn("Boş Sütun", out)
        self.assertNotIn("Şükrü", out)
        return s, data

    def test_xlsx(self):
        s, data = self.check_main(self.xlsx([HEADER] + rows()))
        self.pspp(s, data)

    def test_xls(self):
        wb = xlwt.Workbook()
        ws = wb.add_sheet("Türkçe Sayfa")
        date = xlwt.easyxf(num_format_str="DD.MM.YYYY")
        for r, row in enumerate([HEADER] + rows()):
            for c, v in enumerate(row):
                if isinstance(v, dt.date):
                    ws.write(r, c, v, date)
                elif v is not None:
                    ws.write(r, c, v)
        path = os.path.join(self.dir, "eski.xls")
        wb.save(path)
        self.check_main(path)

    def test_libreoffice_files(self):
        if not shutil.which("libreoffice"):
            self.skipTest("libreoffice yok")
        src = self.xlsx([HEADER] + rows())
        for kind in ("xls", "xlsx"):
            out = os.path.join(self.dir, kind)
            subprocess.run(["libreoffice", f"-env:UserInstallation=file:///tmp/lo_{os.getpid()}",
                            "--headless", "--convert-to", kind, "--outdir", out, src],
                           check=True, capture_output=True, timeout=100)
            self.check_main(os.path.join(out, "anket." + kind))

    def test_csv(self):
        lines = [HEADER] + rows()
        text = "\r\n".join(";".join(
            "" if v is None else v.strftime("%d.%m.%Y") if isinstance(v, dt.date)
            else str(v).replace(".", ",") if isinstance(v, float) else str(v)
            for v in r) for r in lines)
        for name, data in (("a.csv", text.encode("cp1254")), ("b.csv", text.encode("utf-8-sig")),
                           ("c.csv", text.encode("utf-8")), ("d.csv", text.encode("utf-16"))):
            with self.subTest(name):
                self.check_main(self.write(data, name))

    def pspp(self, s, data):
        if not shutil.which("pspp"):
            self.skipTest("pspp yok")
        with open(os.path.join(self.dir, "v.csv"), "w", encoding="utf-8") as f:
            for r in data[1:]:
                f.write(";".join(v.strftime("%d.%m.%Y") if isinstance(v, dt.datetime)
                                 else str(v) for v in r) + "\n")
        spec = " ".join(n + (" A60" if n == "ad_soyad" else " DATE11" if "tarih" in n else " F8.2")
                        for n in data[0])
        body = re.sub(r"GET DATA.*?EXECUTE\.", "", s, flags=re.S)
        body = (f"GET DATA /TYPE=TXT /FILE='v.csv' /ENCODING='UTF-8' /DELIMITERS=';' "
                f"/VARIABLES={spec}.\n" + body.replace("\r", "")
                + "\nDISPLAY DICTIONARY.\nFREQUENCIES cinsiyet ogrenim_durumu.\n")
        with open(os.path.join(self.dir, "t.sps"), "w", encoding="utf-8") as f:
            f.write(body)
        p = subprocess.run(["pspp", "--syntax-encoding=UTF-8", "-O", "format=csv", "t.sps"],
                           cwd=self.dir, capture_output=True, text=True,
                           env={**os.environ, "LC_ALL": "C.UTF-8"})
        self.assertEqual(p.returncode, 0, p.stdout + p.stderr)
        self.assertNotRegex(p.stdout + p.stderr, r"(?i)error:|warning:")
        self.assertIn("Kesinlikle katılıyorum", p.stdout)
        self.assertRegex(p.stdout, r"Kadın,20,")


class Details(Base):
    def test_spss20_encoding(self):
        path = self.xlsx([["Görüş →"]] + [["Şıklı"], ["Iğdır"]] * 3)
        out, raw, _ = self.run_app(path, "--spss", "20")
        s = raw.decode("cp1254")
        self.assertIn("Windows-1254", s)
        self.assertIn("gorus 'Görüş ?'", s)
        self.assertIn("1 'Iğdır'", s)   # ı, ş'den önce
        self.assertIn('karakter "?" oldu', out)
        self.assertIn("öğrenci işi", s)  # GET DATA yolu

    def test_long_labels(self):
        q = "Çok uzun 'soru' metni ğüşiöç. " * 15
        out, raw, _ = self.run_app(self.xlsx([[q]] + [[1.5]] * 5))
        s = raw.decode("utf-8-sig")
        block = s.split("VARIABLE LABELS")[1].split(".\r\n")[0]
        label = "".join(p.replace("''", "'") for p in re.findall(r"'((?:[^']|'')*)'", block))
        self.assertLessEqual(len(label.encode()), 256)
        self.assertGreater(len(label.encode()), 250)
        self.assertTrue(re.sub(r"\s+", " ", q).startswith(label), label)
        self.assertTrue(all(len(l.encode()) <= 256 for l in s.split("\r\n")))
        self.assertIn("kısaltıldı", out)

    def test_names(self):
        _, _, d = self.run_app(self.xlsx([["All", "AND", "yaş", "YAŞ", "Yas", None, "??", "İl/İlçe"],
                                          [1.5] * 8]))
        self.assertEqual(d[0], ["all_1", "and_1", "yas", "yas_2", "yas_3", "degisken_6",
                                "degisken_7", "il_ilce"])

    def test_text_numbers(self):
        out, _, d = self.run_app(self.xlsx([["gelir", "tel", "belirsiz", "karışık", "tr", "kod"]] + [
            ["1.250,75", "05321234567", "1.234", 5, "1.250", "1"],
            ["12.500", "05321234568", "2.345", "20 yaş", "3,5", "2"],
            ["-3", "05321234569", "3.456", 7, "4", "1"],
            ["7", "05321234560", "4.456", 8, "5", "2"]]))
        self.assertEqual([r[0] for r in d[1:]], [1250.75, 12500, -3, 7])
        self.assertEqual([r[1] for r in d[1:3]], ["05321234567", "05321234568"])
        self.assertEqual(d[1][2], "1.234")
        self.assertEqual([r[3] for r in d[1:]], ["5", "20 yaş", "7", "8"])
        self.assertEqual([r[4] for r in d[1:]], [1250, 3.5, 4, 5])
        self.assertEqual([r[5] for r in d[1:]], [1, 2, 1, 2])
        self.assertIn("ilki satır 3", out)

    def test_similar_answers_warn(self):
        out, _, _ = self.run_app(self.xlsx([["il"]] + [["Aydın"], ["Aydin"], ["Bolu"]] * 4))
        self.assertIn("aynı cevap olabilir", out)

    def test_personal_data(self):
        out, raw, _ = self.run_app(self.xlsx(
            [["Kod", "Tel", "Mail", "Okul adı", "Adı", "Din", "Dinlenme süresi", "No"]] + [
                ["10000000146", "0532 123 45 67", "a@b.com", "Gazi", "Ayşe", "X", "Az", 10000000146],
                ["10000000146", "+90 532 123 45 67", "a@b.com", "Gazi", "Ayşe", "X", "Az", 10000000146],
                ["10000000146", "5321234567", "c@b.com", "Fen", "Ayşe", "X", "Az", 10000000146]] * 3))
        s = raw.decode("utf-8-sig")
        for text in ("kod sütununda kişisel veri olabilir: T.C.", "tel sütununda", "mail sütununda",
                     "adi sütununda", "din sütununda", "no sütununda kişisel veri olabilir: T.C."):
            self.assertIn(text, out)
        self.assertNotIn("okul_adi sütununda", out)
        self.assertNotIn("dinlenme_suresi sütununda", out)
        for value in ("10000000146", "a@b.com", "Ayşe", "0532"):
            self.assertNotIn(value, s)
            self.assertNotIn(value, out)
        self.assertIn("'Gazi'", s)

    def test_code_column(self):
        levels = [("Dusuk Risk", 1), ("Orta Risk", 2), ("Yuksek Risk", 3), ("Kritik Risk", 4)]
        out, raw, d = self.run_app(self.xlsx([["Risk", "Risk_Kod", "Big_Kod"]] + [
            [levels[i % 4][0], levels[i % 4][1], i % 2] for i in range(40)]))
        self.assertEqual([r[0] for r in d[1:5]], [1, 2, 3, 4])
        self.assertRegex(raw.decode("utf-8-sig"), r"Risk_Kod\r\n    1 'Dusuk Risk'\r\n    2 'Orta")
        self.assertIn("Risk_Kod sütunundan alındı", out)

    def test_number_with_year(self):
        path = self.xlsx([["Not"], ["Ad", "Employees", "Ülke"]] + [
            ["A", "66,649 (2025)", "TR"], ["B", "663 (2024)", "TR"], ["C", "Above 10,000 (2024)", "TR"],
            ["D", "11 - 50 (2025)", "TR"], ["E", "1,194 (2025)", "TR"], ["F", "7 (2017)", "TR"]])
        out, _, d = self.run_app(path, "--uzerine-yaz")
        self.assertEqual(d[1][1], "66,649 (2025)")
        self.assertIn("4 hücre sayıya çevrilir", out)
        self.assertIn("aynı değer olan sütunlar: ulke", out)
        _, raw, d = self.run_app(path, "--uzerine-yaz", "--sayi", "employees")
        self.assertEqual([r[1] for r in d[1:]], [66649, 663, None, None, 1194, 7])
        self.assertIn("employees (SCALE)", raw.decode("utf-8-sig"))

    def test_decimal_evidence(self):
        def run(text):
            _, _, d = self.run_app(self.write(text.encode()), "--uzerine-yaz")
            return [r[:2] for r in d[1:]]
        # aynı sütunda kanıt var
        self.assertEqual(run("a,b\n1.234,x1\n7.6795,x2\n0.212,x3\n")[0][0], 1.234)
        # kanıt başka sütunda
        self.assertEqual(run("a,b\n1.234,5.5\n2.345,6.25\n")[0], [1.234, 5.5])
        # binlik noktalı Türkçe dosya: yanlışlıkla 1,234 yapılmamalı
        self.assertEqual(run("a;b\n1.234;5,5\n2.345;6,25\n")[0], ["1.234", 5.5])
        # binlik virgüllü İngilizce dosya
        self.assertEqual(run('a,b\n"1,234",5.5\n"2,345",6.25\n')[0], ["1,234", 5.5])
        # hiç kanıt yok
        self.assertEqual(run("a;b\n1.234;x\n2.345;y\n")[0][0], "1.234")

    def test_ascii_scale(self):
        _, raw, d = self.run_app(self.xlsx([["Risk düzeyi"]] + [["Dusuk Risk"], ["Kritik Risk"], ["Orta Risk"]] * 5))
        self.assertEqual([r[0] for r in d[1:4]], [1, 4, 2])
        self.assertIn("ORDINAL", raw.decode("utf-8-sig"))

    def test_ordered_with_common_word(self):
        words = ["Dusuk Risk", "Orta Risk", "Yuksek Risk", "Cok Yuksek Risk"]
        rows = [[words[i % 4], i % 4 + 1, ["Enerji", "Çelik", "Ağaç"][i % 3], [3, 1, 2][i % 3]] for i in range(48)]
        _, raw, d = self.run_app(self.xlsx([["Risk", "Risk_Kod", "Sektor", "Sektor_Kod"]] + rows))
        s = raw.decode("utf-8-sig")
        self.assertEqual([r[0] for r in d[1:5]], [1, 2, 3, 4])
        self.assertEqual([r[2] for r in d[1:4]], [3, 1, 2])
        self.assertIn("Risk Risk_Kod (ORDINAL)", s)
        self.assertIn("Sektor Sektor_Kod (NOMINAL)", s)
        self.assertIn("Sektor Sektor_Kod\r\n    1 'Çelik'\r\n    2 'Ağaç'\r\n    3 'Enerji'", s)

    def test_items_of_one_scale_share_codes(self):
        full = ["Çok düşük", "Düşük", "Orta", "Yüksek", "Çok yüksek"]
        rows = [[full[1 + i % 3], full[i % 5]] for i in range(45)]
        _, _, d = self.run_app(self.xlsx([["m1", "m2"]] + rows))
        self.assertEqual([r[0] for r in d[1:4]], [2, 3, 4])
        _, _, d = self.run_app(self.xlsx([["m1"]] + [r[:1] for r in rows]), "--uzerine-yaz")
        self.assertEqual([r[0] for r in d[1:4]], [1, 2, 3])

    def test_external_codebook(self):
        self.codebook([[1, 1, 2.5]], "1=Kadın; 2=Erkek")
        book = os.path.join(self.dir, "anket.xlsx")
        csv = self.write("Kat_ID;Cinsiyet;Puan\n1;1;2,5\n2;2;3,5\n".encode())
        given = "Z:" + book.replace("/", "\\") if WINE else book
        _, raw, _ = self.run_app(csv, "--uzerine-yaz", "--kod-kitabi", given)
        self.assertIn("1 'Kadın'", raw.decode("utf-8-sig"))
        given = "Z:" + csv.replace("/", "\\") if WINE else csv
        self.assertIn("bulunamadı", self.run_app(csv, "--kod-kitabi", given, ok=False))

    def test_title_row_and_uncomputed_formula(self):
        out, _, _ = self.run_app(self.xlsx([["RAPOR"], [], ["a", "b", "c"], [1.5, 2.5, "=A4+B4"]]))
        self.assertIn("olarak 3. satır seçildi", out)
        out, _, _ = self.run_app(os.path.join(self.dir, "anket.xlsx"), "--baslik", "1", "--uzerine-yaz")
        self.assertIn("başlıkları 3. satırda", out)
        self.assertIn("1 hücrede sonucu kaydedilmemiş formül", out)

    def test_codebook_string_type(self):
        self.book_type = "String"
        _, s, d = self.codebook([[i, ["Kadın", "Erkek"][i % 2], i + .5] for i in range(40)], "Kadın / Erkek")
        self.assertEqual([r[1] for r in d[1:3]], ["Kadın", "Erkek"])
        self.assertNotIn("VALUE LABELS", s)

    book_type = "Numeric"

    def codebook(self, data, codes):
        path = self.xlsx([["Kat_ID", "Cinsiyet", "Puan"]] + data)
        wb = openpyxl.load_workbook(path)
        ws = wb.create_sheet("Kod Kitabı")
        for r in (["KİTAP"], [], ["Değişken Adı", "SPSS Tipi", "Ölçek", "Değişken Etiketi", "Değer Kodları"],
                  ["Kat_ID", "Numeric", "Nominal", "Sıra, no", "1 – 144"],
                  ["Cinsiyet", self.book_type, "Nominal", "Çalışan cinsiyeti", codes],
                  ["Puan", "Numeric", "Scale", "İş puanı (0–100)", "Sürekli (Ort = 3)"]):
            ws.append(r)
        wb.save(path)
        out, raw, d = self.run_app(path)
        return out, raw.decode("utf-8-sig"), d

    def test_codebook(self):
        out, s, d = self.codebook([[i, 1 + i % 2, i % 5] for i in range(1, 41)],
                                  "1 = Kadın, evli (n=20); 2 = Erkek (n = 20)")
        self.assertIn("3 sütuna uygulandı", out)
        self.assertEqual(d[0], ["Kat_ID", "Cinsiyet", "Puan"])
        self.assertIn("Cinsiyet\r\n    1 'Kadın, evli'\r\n    2 'Erkek'.", s)
        self.assertIn("Kat_ID 'Sıra, no'", s)
        self.assertIn("Kat_ID Cinsiyet (NOMINAL)\r\n  /Puan (SCALE)", s)
        self.assertNotIn("'144'", s)
        self.assertNotIn("...", s)

    def test_codebook_with_text_answers(self):
        rows = [[i, ["Kadın", "Erkek"][i % 2], i + .5] for i in range(40)]
        _, s, d = self.codebook(rows, "0=Erkek, 1=Kadın")
        self.assertEqual([r[1] for r in d[1:3]], [1, 0])

    def test_codebook_mismatch(self):
        rows = [[i, ["Kadın", "Erkek"][i % 2], i + .5] for i in range(40)]
        out, _, d = self.codebook(rows, "0=Bay, 1=Bayan")
        self.assertIn("tam eşleşmiyor", out)
        self.assertEqual([r[1] for r in d[1:3]], [1, 2])

    def test_codebook_unknown_code(self):
        out, _, _ = self.codebook([[i, 1 + i % 3, 2.5] for i in range(30)], "1: Kadın\n2: Erkek")
        self.assertIn("10 hücrede kod kitabında olmayan", out)

    def test_sheet_header_and_options(self):
        path = self.xlsx([["Rapor"], [], ["Yaş"], [20.5], [], [30.5]])
        wb = openpyxl.load_workbook(path)
        wb.create_sheet("İkinci").append(["x"])
        wb.save(path)
        _, raw, d = self.run_app(path, "--sayfa", "sayfa1", "--baslik", "3", "--yalniz-etiket")
        self.assertEqual(d, [["yas"], [20.5], [30.5]])
        self.assertNotIn(b"GET DATA", raw)
        self.assertIn("altında veri yok", self.run_app(path, "--sayfa", "ikinci", ok=False))
        self.assertIn("İkinci", self.run_app(path, "--sayfa", "yok", ok=False))

    def test_does_not_overwrite(self):
        path = self.xlsx([["a"], [1.5]])
        self.run_app(path)
        mine = os.path.join(self.dir, "anket_syntax.sps")
        with open(mine, "w") as f:
            f.write("benim")
        self.run_app_raw(path)
        with open(mine) as f:
            self.assertEqual(f.read(), "benim")
        self.assertTrue(os.path.exists(os.path.join(self.dir, "anket_syntax (2).sps")))

    def run_app_raw(self, path):
        given = "Z:" + path.replace("/", "\\") if WINE else path
        subprocess.run([*CMD, given, "--spss", "27"], check=True, capture_output=True)

    def test_errors_bools_times(self):
        out, raw, d = self.run_app(self.xlsx([["f", "b", "s", "z"]] + [
            ["#N/A", True, dt.time(9, 30), dt.datetime(2026, 1, 2, 12, 0)],
            [2.5, False, dt.time(10, 0), dt.datetime(2026, 1, 3, 0, 0)]]))
        self.assertEqual([r[1] for r in d[1:]], [1, 0])
        self.assertIsNone(d[1][0])
        self.assertEqual(d[1][2], dt.time(9, 30))
        self.assertEqual(d[1][3], dt.datetime(2026, 1, 2, 12, 0))
        self.assertIn("Excel hatası", out)

    def test_bad_files(self):
        for name, data in (("a.xlsx", b"PK\x03\x04bozuk"), ("b.xls", b"\xd0\xcf\x11\xe0" + b"\0" * 600),
                           ("c.xls", b"<html><table>"), ("d.csv", b""), ("e.csv", b"\x00\x01\x02\x03"),
                           ("f.xls", b"\xd0\xcf\x11\xe0")):
            with self.subTest(name):
                out = self.run_app(self.write(data, name), ok=False)
                self.assertIn("HATA:", out)
                self.assertNotIn("Beklenmeyen", out)

    def test_xls_long_shared_strings(self):
        """Metin tablosu birden çok CONTINUE kaydına bölünür."""
        wb = xlwt.Workbook()
        ws = wb.add_sheet("a")
        ws.write(0, 0, "metin")
        texts = [("ığüşöç" if i % 2 else "abc ") * 60 + str(i) for i in range(400)]
        for i, t in enumerate(texts):
            ws.write(i + 1, 0, t)
        path = os.path.join(self.dir, "u.xls")
        wb.save(path)
        _, _, d = self.run_app(path)
        self.assertEqual([r[0] for r in d[1:]], texts)

    def test_unrelated_code_column(self):
        _, raw, _ = self.run_app(self.xlsx([["Şehir", "Risk_Kod"]] + [["Ankara", 7], ["İzmir", 9]] * 4))
        s = raw.decode("utf-8-sig")
        self.assertIn("1 'Ankara'", s)
        self.assertNotIn("7 'Ankara'", s)

    def test_stray_far_cell(self):
        path = self.xlsx([["a", "b"], [1.5, "x"], [2.5, "y"]])
        wb = openpyxl.load_workbook(path)
        wb.active["XFD1048576"] = "son"
        wb.save(path)
        _, _, d = self.run_app(path)
        self.assertEqual([r[:2] for r in d[1:3]], [[1.5, "x"], [2.5, "y"]])

    def test_long_path(self):
        sub = os.path.join(self.dir, *["u" * 40] * 4)
        os.makedirs(sub)
        path = os.path.join(sub, "a.xlsx")
        shutil.copy(self.xlsx([["a"], [1.5]]), path)
        _, raw, _ = self.run_app(path)
        line = [l for l in raw.decode("utf-8-sig").split("\r\n") if "/FILE=" in l][0]
        self.assertTrue(line.endswith("a_kodlu.xlsx'"), line)

    def test_big(self):
        path = self.xlsx([["a", "b", "c"]] + [[i + .5, f"kişi {i}", "Evet"] for i in range(30000)])
        _, _, d = self.run_app(path)
        self.assertEqual(d[-1], [29999.5, "kişi 29999", 1])


if __name__ == "__main__":
    unittest.main()

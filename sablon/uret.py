r"""OEE ve Duruş Maliyeti Excel şablonu üretici (Hat B dijital ürün; CEO PARA_HATTI 29 Kas). Claude KULLANMAZ.
Formüller staging/oee-hesaplayici (web aracı) ile AYNI tanım: Kullanılabilirlik x Performans x Kalite; kayıp şelalesi (duruş + hız + kalite kaybı + değerli süre = planlı);
kaybedilen adet; kayıp zaman TL + hurda TL; yıllık projeksiyon. Örnek veri SAHTEDİR (gerçek fabrika verisi yok).
Çıktı: data/para/urun/OEE_Durus_Maliyeti_Sablonu.xlsx   Kullanım: python tools/oee_sablon_uret.py [çıktı.xlsx]"""
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = Path(__file__).resolve().parent.parent
CIKTI = ROOT / "data" / "para" / "urun" / "OEE_Durus_Maliyeti_Sablonu.xlsx"
KOYU, GIRDI, CIKTI_RENK = "1F3A5F", "FFF2CC", "E2EFDA"
ince = Side(style="thin", color="BBBBBB")
KENAR = Border(left=ince, right=ince, top=ince, bottom=ince)
SATIR_N = 300   # günlük kayıt satır sayısı

# Hesaplayıcı sayfası hücreleri (testler bunları kullanır)
H = {"planli": "C5", "durus": "C6", "cevrim": "C7", "toplam": "C8", "hatali": "C9", "tl_dk": "C10", "malzeme": "C11", "hedef": "C12", "vardiya": "C13",
     "calisma": "C17", "A": "C18", "P": "C19", "K": "C20", "OEE": "C21", "hedef_fark": "C22",
     "s_durus": "C25", "s_hiz": "C26", "s_kalite": "C27", "s_deger": "C28", "s_toplam": "C29",
     "kayip_adet": "C31", "kayip_tl": "C32", "hurda_tl": "C33", "toplam_tl": "C34", "yillik_tl": "C35"}


def _baslik(ws, hucre, metin, genis=None):
    ws[hucre] = metin
    ws[hucre].font = Font(bold=True, color="FFFFFF")
    ws[hucre].fill = PatternFill("solid", fgColor=KOYU)
    ws[hucre].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def hesaplayici(wb: Workbook) -> None:
    ws = wb.active
    ws.title = "Hesaplayici"
    ws.column_dimensions["A"].width = 3
    ws.column_dimensions["B"].width = 46
    ws.column_dimensions["C"].width = 18
    ws.column_dimensions["D"].width = 60
    ws["B2"] = "OEE ve Duruş Maliyeti Hesaplayıcı"
    ws["B2"].font = Font(bold=True, size=16, color=KOYU)
    ws["B3"] = "Sarı hücreleri doldurun; yeşil hücreler otomatik hesaplanır. Örnek değerler sahtedir."
    ws["B3"].font = Font(italic=True, color="666666")
    _baslik(ws, "B4", "GİRDİLER")
    _baslik(ws, "C4", "Değer")
    _baslik(ws, "D4", "Açıklama")
    girdiler = [
        ("planli", "Planlı üretim süresi (dk)", 420, "Vardiya süresi eksi planlı molalar"),
        ("durus", "Plansız duruş (dk)", 55, "Arıza, ayar, malzeme bekleme"),
        ("cevrim", "İdeal çevrim süresi (sn/adet)", 30, "Makinenin en iyi tutarlı hızı"),
        ("toplam", "Toplam üretilen adet", 640, "İyi + hatalı"),
        ("hatali", "Hatalı (hurda/yeniden işlem) adet", 18, ""),
        ("tl_dk", "Kayıp zaman maliyeti (₺/dk)", 120, "Kayıp zamanın dakika başı değeri (işçilik + enerji + kapasite)"),
        ("malzeme", "Birim malzeme maliyeti (₺/adet)", 85, "Hurda adet için malzeme kaybı"),
        ("hedef", "Hedef OEE", 0.85, "Dünya standardı ~%85"),
        ("vardiya", "Yılda vardiya sayısı", 250, "Yıllık projeksiyon için"),
    ]
    for i, (anahtar, ad, deger, ack) in enumerate(girdiler):
        r = 5 + i
        ws[f"B{r}"], ws[f"C{r}"], ws[f"D{r}"] = ad, deger, ack
        ws[f"C{r}"].fill = PatternFill("solid", fgColor=GIRDI)
        ws[f"B{r}"].border = ws[f"C{r}"].border = KENAR
    ws["C12"].number_format = "0%"
    dv = DataValidation(type="decimal", operator="greaterThan", formula1="0", allow_blank=False, showErrorMessage=True,
                        errorTitle="Geçersiz değer", error="0'dan büyük bir sayı girin.")
    ws.add_data_validation(dv)
    for c in ("C5", "C7", "C8"):
        dv.add(ws[c])
    dv2 = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", showErrorMessage=True, errorTitle="Geçersiz değer", error="Negatif olamaz.")
    ws.add_data_validation(dv2)
    for c in ("C6", "C9", "C10", "C11"):
        dv2.add(ws[c])

    _baslik(ws, "B15", "OEE")
    _baslik(ws, "C15", "Sonuç")
    _baslik(ws, "D15", "Formül")
    ws["B16"] = "Girdi kontrolü"
    ws["C16"] = '=IF(OR(C6>=C5,C9>C8,C7<=0,C8<=0),"HATA: girdileri kontrol edin","Tamam")'
    ws["D16"] = "Duruş < planlı, hatalı ≤ toplam, çevrim > 0, adet > 0"
    satirlar = [
        (17, "Çalışma süresi (dk)", "=C5-C6", "0.0", "Planlı − duruş"),
        (18, "Kullanılabilirlik", "=C17/C5", "0.0%", "Çalışma ÷ planlı"),
        (19, "Performans", "=C7*C8/60/C17", "0.0%", "İdeal çevrim × toplam adet ÷ çalışma süresi"),
        (20, "Kalite", "=(C8-C9)/C8", "0.0%", "İyi adet ÷ toplam adet"),
        (21, "OEE", "=C18*C19*C20", "0.0%", "Kullanılabilirlik × Performans × Kalite"),
        (22, "Hedefe fark (puan)", "=(C21-C12)*100", "+0.0;-0.0", "Negatif = hedefin altında"),
    ]
    for r, ad, f, fmt, ack in satirlar:
        ws[f"B{r}"], ws[f"C{r}"], ws[f"D{r}"] = ad, f, ack
        ws[f"C{r}"].number_format = fmt
        ws[f"C{r}"].fill = PatternFill("solid", fgColor=CIKTI_RENK)
        ws[f"B{r}"].border = ws[f"C{r}"].border = KENAR
    ws["B21"].font = ws["C21"].font = Font(bold=True, size=13)
    ws.conditional_formatting.add("C21", CellIsRule(operator="lessThan", formula=["$C$12-0.1"], fill=PatternFill("solid", bgColor="F8CBAD")))
    ws.conditional_formatting.add("C21", CellIsRule(operator="greaterThanOrEqual", formula=["$C$12"], fill=PatternFill("solid", bgColor="C6E0B4")))

    _baslik(ws, "B24", "KAYIP ŞELALESİ (dk)")
    _baslik(ws, "C24", "Dakika")
    _baslik(ws, "D24", "Toplamı planlı süreye eşittir")
    sel = [
        (25, "Duruş kaybı", "=C6"),
        (26, "Hız kaybı", "=MAX(0,C17-C7*C8/60)"),
        (27, "Kalite kaybı", "=C7*C9/60"),
        (28, "Değerli süre", "=C7*(C8-C9)/60"),
        (29, "Toplam (kontrol = planlı)", "=SUM(C25:C28)"),
    ]
    for r, ad, f in sel:
        ws[f"B{r}"], ws[f"C{r}"] = ad, f
        ws[f"C{r}"].number_format = "0.0"
        ws[f"C{r}"].fill = PatternFill("solid", fgColor=CIKTI_RENK)
        ws[f"B{r}"].border = ws[f"C{r}"].border = KENAR
    ws["D29"] = '=IF(ABS(C29-C5)<0.5,"✔ toplam planlıya eşit","⚠ performans %100\'ü aşıyor (hız kaybı 0 alındı)")'

    _baslik(ws, "B30", "MALİYET")
    _baslik(ws, "C30", "Değer")
    _baslik(ws, "D30", "Not")
    mal = [
        (31, "Kaybedilen adet", "=(C5-C28)*60/C7", "#,##0", "Kapasite − iyi adet"),
        (32, "Kayıp zaman maliyeti (₺)", "=(C25+C26+C27)*C10", "#,##0", "(Duruş + hız + kalite kaybı dk) × ₺/dk"),
        (33, "Hurda malzeme maliyeti (₺)", "=C9*C11", "#,##0", "Hatalı adet × birim malzeme (zaman kaybından AYRI; çift sayım yok)"),
        (34, "TOPLAM KAYIP (₺)", "=C32+C33", "#,##0", ""),
        (35, "Yıllık projeksiyon (₺)", "=C34*C13", "#,##0", "Bu vardiyanın yılda tekrarı varsayımı"),
    ]
    for r, ad, f, fmt, ack in mal:
        ws[f"B{r}"], ws[f"C{r}"], ws[f"D{r}"] = ad, f, ack
        ws[f"C{r}"].number_format = fmt
        ws[f"C{r}"].fill = PatternFill("solid", fgColor=CIKTI_RENK)
        ws[f"B{r}"].border = ws[f"C{r}"].border = KENAR
    ws["B34"].font = ws["C34"].font = Font(bold=True)


def gunluk(wb: Workbook) -> None:
    ws = wb.create_sheet("Gunluk_Kayit")
    basliklar = ["Tarih", "Vardiya", "Hat", "Planlı (dk)", "Duruş (dk)", "Çevrim (sn)", "Toplam adet", "Hatalı adet",
                 "Kullanılabilirlik", "Performans", "Kalite", "OEE", "Kayıp dk", "Kayıp + hurda (₺)", "Çalışma (dk)"]
    for i, b in enumerate(basliklar, 1):
        c = ws.cell(row=1, column=i, value=b)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=KOYU)
        c.alignment = Alignment(horizontal="center", wrap_text=True)
        ws.column_dimensions[c.column_letter].width = 14
    ws.freeze_panes = "A2"
    ornek = [
        ("2026-01-05", "Sabah", "Hat-1", 420, 40, 30, 650, 12), ("2026-01-05", "Akşam", "Hat-1", 420, 85, 30, 590, 25),
        ("2026-01-05", "Sabah", "Hat-2", 420, 25, 45, 430, 9), ("2026-01-06", "Sabah", "Hat-1", 420, 55, 30, 640, 18),
        ("2026-01-06", "Akşam", "Hat-2", 420, 110, 45, 350, 30), ("2026-01-07", "Sabah", "Hat-1", 420, 30, 30, 670, 10),
        ("2026-01-07", "Sabah", "Hat-2", 420, 60, 45, 400, 14), ("2026-01-08", "Akşam", "Hat-1", 420, 70, 30, 610, 22),
    ]
    for r in range(2, SATIR_N + 2):
        if r - 2 < len(ornek):
            for c, v in enumerate(ornek[r - 2], 1):
                ws.cell(row=r, column=c, value=v)
        ok = f"AND(ISNUMBER(D{r}),ISNUMBER(G{r}),D{r}>0,G{r}>0,E{r}<D{r},H{r}<=G{r},F{r}>0)"
        ws[f"I{r}"] = f'=IF({ok},(D{r}-E{r})/D{r},"")'
        ws[f"J{r}"] = f'=IF({ok},F{r}*G{r}/60/(D{r}-E{r}),"")'
        ws[f"K{r}"] = f'=IF({ok},(G{r}-H{r})/G{r},"")'
        ws[f"L{r}"] = f'=IF({ok},I{r}*J{r}*K{r},"")'
        ws[f"M{r}"] = f'=IF({ok},E{r}+MAX(0,(D{r}-E{r})-F{r}*G{r}/60)+F{r}*H{r}/60,"")'
        ws[f"N{r}"] = f'=IF({ok},M{r}*Hesaplayici!$C$10+H{r}*Hesaplayici!$C$11,"")'
        ws[f"O{r}"] = f'=IF({ok},D{r}-E{r},"")'
        for c in "IJKL":
            ws[f"{c}{r}"].number_format = "0.0%"
        ws[f"M{r}"].number_format = "0.0"
        ws[f"N{r}"].number_format = "#,##0"
    ws.conditional_formatting.add(f"L2:L{SATIR_N + 1}", CellIsRule(operator="lessThan", formula=["Hesaplayici!$C$12-0.1"], fill=PatternFill("solid", bgColor="F8CBAD")))


def ozet(wb: Workbook) -> None:
    ws = wb.create_sheet("Ozet")
    ws.column_dimensions["A"].width = 30
    for c in "BCDEF":
        ws.column_dimensions[c].width = 16
    ws["A1"] = "Özet (Günlük_Kayıt'tan otomatik)"
    ws["A1"].font = Font(bold=True, size=14, color=KOYU)
    son = SATIR_N + 1
    gk = "Gunluk_Kayit"
    satir = [
        ("Kayıt sayısı", f'=COUNT({gk}!L2:L{son})', "0"),
        ("Ağırlıklı OEE (çalışma süresine göre)", f'=IFERROR(SUMPRODUCT({gk}!O2:O{son},{gk}!L2:L{son})/SUM({gk}!O2:O{son}),"")', "0.0%"),
        ("Toplam duruş (dk)", f'=SUMIFS({gk}!E2:E{son},{gk}!L2:L{son},">=0")', "#,##0"),
        ("Toplam kayıp + hurda (₺)", f'=SUM({gk}!N2:N{son})', "#,##0"),
    ]
    for i, (ad, f, fmt) in enumerate(satir, 3):
        ws[f"A{i}"], ws[f"B{i}"] = ad, f
        ws[f"B{i}"].number_format = fmt
    ws["A9"] = "Hat bazında"
    ws["A9"].font = Font(bold=True)
    for j, b in enumerate(["Hat", "Kayıt", "Duruş (dk)", "Kayıp + hurda (₺)"], 1):
        _baslik(ws, f"{'ABCD'[j - 1]}10", b)
    for k, hat in enumerate(["Hat-1", "Hat-2", "Hat-3"], 11):
        ws[f"A{k}"] = hat
        ws[f"B{k}"] = f'=COUNTIFS({gk}!C2:C{son},A{k},{gk}!L2:L{son},">=0")'
        ws[f"C{k}"] = f'=SUMIFS({gk}!E2:E{son},{gk}!C2:C{son},A{k},{gk}!L2:L{son},">=0")'
        ws[f"D{k}"] = f'=SUMIFS({gk}!N2:N{son},{gk}!C2:C{son},A{k})'
        ws[f"D{k}"].number_format = "#,##0"
    ws["A15"] = "Hat adlarını Günlük_Kayıt'ta kullandığınız adlarla değiştirebilirsiniz (A11:A13)."
    ws["A15"].font = Font(italic=True, color="666666")


def okuma(wb: Workbook) -> None:
    ws = wb.create_sheet("Okuma", 0)
    ws.column_dimensions["A"].width = 110
    satirlar = [
        ("OEE ve Duruş Maliyeti Şablonu", True),
        ("", False),
        ("Ne işe yarar: bir vardiyanın OEE'sini (Kullanılabilirlik × Performans × Kalite) ve kayıp zamanın/hurdanın TL karşılığını hesaplar; günlük kayıt tutarsanız hat ve dönem özetini verir.", False),
        ("1) 'Hesaplayici' sayfası: tek vardiya. Sarı hücreleri kendi değerlerinizle değiştirin.", False),
        ("2) 'Gunluk_Kayit' sayfası: her vardiya/hat için bir satır (sarı sütunlar A–H); I–N sütunları otomatik hesaplanır. 300 satıra kadar hazır.", False),
        ("3) 'Ozet' sayfası: toplam duruş, ağırlıklı OEE, toplam kayıp ve hat bazlı özet (Hat adlarını A11:A13'te düzenleyin).", False),
        ("", False),
        ("Tanımlar: Kullanılabilirlik = (planlı − duruş) ÷ planlı · Performans = ideal çevrim × toplam adet ÷ çalışma süresi · Kalite = iyi adet ÷ toplam adet.", False),
        ("Kayıp şelalesi: planlı süre = duruş + hız kaybı + kalite kaybı + değerli süre (toplam her zaman planlıya eşit). Hurda malzeme zaman kaybından AYRI kalemdir (çift sayım yok).", False),
        ("Sınırlar: genel bir hesap; ideal çevrim süresini doğru girmek sonucu belirler. Örnek veriler sahtedir.", False),
        ("Excel 2016+ ve LibreOffice Calc ile çalışır; makro ve dış bağlantı yoktur, verileriniz bilgisayarınızda kalır.", False),
    ]
    for i, (t, kalin) in enumerate(satirlar, 1):
        ws[f"A{i}"] = t
        ws[f"A{i}"].alignment = Alignment(wrap_text=True, vertical="top")
        if kalin:
            ws[f"A{i}"].font = Font(bold=True, size=16, color=KOYU)


def uret(yol: Path | None = None) -> Path:
    yol = yol or CIKTI
    wb = Workbook()
    hesaplayici(wb)
    gunluk(wb)
    ozet(wb)
    okuma(wb)
    yol.parent.mkdir(parents=True, exist_ok=True)
    wb.save(yol)
    return yol


if __name__ == "__main__":
    print(uret(Path(sys.argv[1]) if len(sys.argv) > 1 else None))
